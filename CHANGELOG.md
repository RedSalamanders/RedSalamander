# Changelog

Entries are generated from [Changes](Changes/README.md). Existing release notes remain in their original locations.

## Unreleased

- Record the I68 follow-up handoff in I69 with replay commands, the Explorer permanent Delete evidence, and the remaining fixture and qualification work.
- Fix approved remote Rename over a case-insensitive destination alias by recording the listed timestamp for the final destination recheck. The displaced file remains available in the reported rollback sibling.
- Check that FTP keeps both files when a collision is skipped and gives no Replace action when it cannot bind the destination. Add a focused replay for collected Copy decisions while disk-full qualification is paused.
- Let Bridge Copy finish independent files before asking about eligible nested collisions within a direct SMB share with stable file and directory IDs.
  A Replace answer for a target that changed while the question was open fails that item and preserves the new target.
- Record a metadata inspection refusal as a failed item in Copy and Move results, with the original kept and already completed items counted.
- Explain when access was denied for removal of a copied original during Move.
- Let the Change Attributes card cancel its running worker. When read-only restoration fails during stream removal, report the affected file alongside the work and failure counts.
- Keep an indeterminate file operation result at task scope so a completed file cannot appear to have an unknown outcome in Issues. The affected file keeps its own diagnostic with its exact paths.
- Preserve cancellation during a managed transfer's source size check, stage Commit and stage metadata transfer. Report the original as kept when an SMB Move cannot confirm delivery and never attempted removal. Explain why bulk source removal requires separate confirmation.
- Print the matching PowerShell restore command when a build fails so the selected platform and configuration can be restored directly, including ASan Debug.
- Show the destination when Preview covers the other pane. Keep large local file selections cancellable during preparation and recheck the selected destination before starting. Distinguish skipped files from failures and refresh the affected panes.
  - Choose which routine file commands ask first in Preferences → Confirmation. Pick a conflict rule in Copy or Move options for one task. Cancel a pasted Move without losing the Cut list.
  - During a Move, remove one conflicting source file or confirm a matching-name rule for regular files. Matching files can have different contents. Protect read-only originals, copied destinations and unpacked files during cleanup. Retain Cut recovery and make Change Attributes cancellable.
  - Finish independent files before asking about conflicts on eligible copies and moves. Retry locked files together during a folder copy. Allow a single retry when a replacement runs out of space and its partial copy is safely removed. Ask before downloading online-only files or losing known download markers, other named streams or extended attributes. Stop the copy if a share cannot identify the file well enough to confirm the loss.
  - Recheck each S3 delivery before removing its source. Keep recovery information when a cloud drive or portable device loses a reply during a Move. Show confirmed deletions even if you skip the rest of a folder.
- Consolidated File Operations plans I18 and I64 into I69. The plan pairs expected results with disk checks for skipped, failed and uncertain operations. It covers locked files, queues, recovery and proposed settings. It follows Explorer for read-only Recycle and separates one-file source deletion from an explicit rule for same-name files during a Move. Implementation and runtime validation remain open.
- The SQLite viewer reports initialization failures and releases its window cleanly after a failed open. Embedded viewers receive live Windows settings changes. Source-built portable ZIPs include DxUi's offline notices, and module provenance records the producer's native build policy.
  The PE viewer crash-control test preserves exact minidump and exception checks under AddressSanitizer.
- Added a File Operations review and plan for safer transfers, clearer access errors and accurate results after user decisions. Explorer comparisons, implementation and live provider tests remain open.
- Keep shared WinGet installer metadata at the manifest root and use the exact GitHub release date for native installation checks and submission.
- Adopt the shared release picker and action. The version PR precedes qualification, and the operator can publish the qualified ZIPs with or without a WinGet submission.
- Corrected the embedded and floating Terminal shortcuts in the guides and
  added Release test steps for the three Terminal questions.
- Added graphical DxUi confirmation buttons for unsafe paste, clipboard
  writes and hyperlink activation in embedded and floating Terminals.
- Reduced Terminal frame stalls with flip presentation on supported graphics
  devices. The Microsoft Basic Render Driver uses the HWND compatibility
  renderer. Terminal skips decoding clipboard writes when its clipboard
  policy is Deny.
- Updated the Terminal engine to libghostty-vt 1.0.2. The private runtime
  uses the signed source and dependency bundle and keeps the Terminal's
  clipboard permissions and bounded image and placement storage.
- Let hosted ARM64 test setup take one fresh foreground capture after an approved stock prompt retires. The bounded retry uses the normal desktop and identity checks. The focused desktop and source-contract tests passed. Native Full Release is the remaining witness.
- Began I59 with signed libghostty-vt 1.0.2 archive and overlay checks, a
  frozen x64 speed baseline, and a staged runtime rollback rehearsal. The
  runtime and DxUi questions have separate qualification and rollback. The
  original end-to-end speed gate applies to both checkpoints.
- Archived I67 (`Specs/Plans/Done/EcosystemAuditRemediation_2026-12-01.md`) to Done with owner-authorized closeout ledger in `Measurements/I67_EcosystemAuditRemediation_2026-12-06/README.md`, updated `Specs/Plans/WIP/README.md` and `Specs/Plans/Done/README.md`, and admitted the Done path in `Tools/Modules/Tooling/SpecInformationArchitecture.psm1` and `Tools/Tests/SpecInformationArchitecture.Tests.ps1`.
- Fixed the remaining four `Commands` self-test and accessibility issues exposed by DxUi API 6:
  - Set localized UIA accessible names on `TextField` and `ComboBox` controls in `RedSalamander/ManagePluginsDialog.cpp`.
  - Bypassed the 1000 ms live-text deferral in `RedSalamander/FolderWindow.FileOperations.Popup.cpp` when synthetic `debugGraphLabelText` test overrides are active so legend text updates publish immediately on redraw.
  - Permitted offscreen-in-`ScrollPanel` matching in `FindExactFileOperationsActionForSelfTest` (`RedSalamander/SelfTest/Commands/Commands.Tests.FileOps.cpp`) for non-disclosure conflict actions such as scrolled destination inspection buttons.
  - Validation: `format.ps1 -Check`, `Tools/Test-Changelog.ps1 -Base origin/main`, `validate.ps1`, and x64 Release and Debug builds pass; full x64 and ARM64 verification runs in hosted `Qualify main Release`.
- Pin the I67 plan link to the original changelog fragment so the reference remains valid after folding.
- Re-scope plan I18 (`Specs/Plans/WIP/UI_ConfirmationPreferencesAndOperationOutcomes_2026-09-08.md`) at `4d7ab8f52`
  after 1,418 commits of drift. Planning documents only; no application behavior changes:
  - Re-anchor the current-state evidence and remove or reuse what I35, I63, I66, I67 and I68 delivered.
  - Record five open owner decisions (default start confirmation vs I66, escalation scope, automatic replacement,
    the D-13 preset, Copy sensitive-loss consent).
  - Replace C0-C6 with tracks T0 to T3 and add the obligations other plans routed to I18. An appendix maps the
    earlier section and slice numbers.
  - Update the I18 rows in `Specs/Plans/WIP/README.md`.
- Amend I18 with a T0 characterization start sequence and a reporting-only T1.1 slice for exact metadata outcomes.
  Keep owner decisions A–E open and give later confirmation settings, Copy consent and archive parity
  separate implementation gates. Reconcile the Local Delete regression, shipped collision and Recycle
  scopes, and desktop test admission with current main.
- Fix five DxUi API 6 regressions revealed by hosted `Qualify main Release` after PR `#512` (`bc0fe4b0a`):
  - Update `Tools/Tests/TerminalPluginSourceContracts.Tests.ps1` to match `GetFolderWindow().IsTerminalInputTarget(msg.hwnd)` in `RedSalamander/RedSalamander.cpp`.
  - Resolve `g_folderWindow` lazily via `GetApplicationFolderWindowForSelfTest()` in `RedSalamander/SelfTest/Commands/Commands.Tests.Runner.cpp` so `Commands` self-tests do not crash at static initialization before `wWinMain` constructs the application `FolderWindow`.
  - Probe native UIA providers through `IUIAutomation::ElementFromHandle` and `get_CurrentProviderDescription` instead of discarding raw `WM_GETOBJECT` transport keys in `RedSalamander/SelfTest/Commands/Commands.Tests.Settings.cpp`, `Tests/ViewerSqliteTests/ViewerSqlite.Tests.Runner.cpp`, and `Tests/ViewerPETests/ViewerPE.Tests.Runner.cpp`.
  - Retire UIA providers and shut down DxUi plugin failure registrations cleanly via `RedSalamander::TestSupport::ScopedPluginModule`, `UiaDisconnectAllProviders()`, and `RedSalamanderPluginShutdown()` in `Tests/ViewerPETests/ViewerPE.Tests.Runner.cpp` (including `ViewerWeb` combo and `ViewerSpace` export-writer unload checks).
- Fixed `Commands` self-test and UI host compatibility issues exposed by upgrading DxUi from API 4 to API 6:
  - Set localized UIA accessible names on DxUi `TextField` and `ComboBox` controls in `RedSalamander/RedSalamander.cpp`, `RedSalamander/Preferences.Plugin.Configuration.cpp`, and `RedSalamander/FolderWindow.FileSystem.cpp`.
  - Synced `AlertPresentationRoot` bounds, invalidated newly recorded command-list frames, avoided double-presenting `RenderInitialFrameForShow()` with `WM_PAINT`, and forwarded registered DxUi frame-pacer messages in `RedSalamander/Ui/AlertOverlayWindow.cpp`.
  - Updated `PreferencesDialog::DebugScrollCategoryTreeByWheelDetents` and `ItemPropertiesWindow::DebugScrollByWheelDetents` for DxUi wheel boundary returns and viewport-centered coordinates.
  - Updated `Commands` UIA discovery, synthetic hover flushing, and owner-thread WGC screenshot message pumping in `RedSalamander/SelfTest/Commands/` and `Tests/TestSupport/TestSupport.Tests.WindowScreenshot.cpp`.
  - Validation: `format.ps1 -Check`, `Test-Changelog.ps1 -Base origin/main`, `validate.ps1`, local x64 Debug/Release builds and non-activating `Commands` smoke tests pass; full x64 + ARM64 qualification runs in hosted `Qualify main Release` after merge.
- Fix the remaining two `Qualify main Release` x64 `Commands` failures (`47511005043`).
  - Scope `cmd_fileops_move_breadcrumb_durable_lifecycle`'s `FailNextLocalFileTransactionWriteForTargetPath` target filter from `L"MoveBreadcrumbs"` to `L".move.json"` so the test's overridden `breadcrumbRoot` path actually matches and intercepts the Move breadcrumb write.
  - Re-resolve the focused `TaskToggleCollapse` UIA `IRawElementProviderSimple` after `redraw()` in `ValidatePendingTaskDisclosureRoutes` (`cmd_pane_fileops_conflict_two_pending_task_identity`) for routes `0` and `1` and include `patternHr`/`queryHr`/`actionHr` diagnostics on `ExpandCollapse` failure.
- Scope shared parallel transfer limit to `1` in `RunFileOperationBulkCollisionPoliciesSelfTest` (`RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.ItemResultReducer.cpp`) so `Task::ExecuteOperation()` runs the sequential collision policy scenarios in deterministic item order, and publish DxUi modal prompt test handles after full construction and initial show (`RedSalamander/FolderWindow.FileSystem.Commands.cpp`).
- Fix hosted `Qualify main Release` regressions and test-isolation hazards exposed after I67 and Move collision rule changes.
  - Isolate `CrashHandlingTests` child probes to a dedicated `childRunId` subdirectory, gate `FailNextLocalFileTransactionWrite` to explicit target-path matching for the move-breadcrumb lifecycle test, preserve `NavigationView` plugin IDs across refresh-cycle reinitialization, and isolate per-pane D3D/D2D devices in `NavigationView` with clean `IconCache` device teardown.
  - Recognize all four DXGI/D2D device-loss codes in `ViewerSpace`, restrict pre-submission `GetEntryInfo` `RetryableNoCommit` receipts in `FileSystemCurl` to auth failures so non-auth lookup errors keep `Indeterminate`, reset and flush popup presentation density in `Commands` and `FileOperations` self-tests, guard `DebugVerifyAlertOverlayModifierAndSysKeyWitness` with `ScopedWindowActivationBlocker` when inactive, keep the Pack ancestor-binding self-test fixture paths compact under `MAX_PATH`, cross SQLite page boundaries in the `CompareDirectories` generation probe, and reconcile `Commands`/`TestHarnessSourceContracts` expectations with Move `SourceSmaller` conflict rules.
- Archive plan H5 (`Specs/Plans/Done/DxUiApi6Adoption_2026-11-25.md`) after merging PR `#512` (`bc0fe4b0a`) and owner closeout confirmation:
  - Retire `H5` from `Specs/Plans/WIP/README.md` and `"DxUi API 6 consumer migration"` from `capabilities.json` `"pending"`, register `Specs/Plans/Done/DxUiApi6Adoption_2026-11-25.md` in `Specs/Plans/Done/README.md`, `SpecInformationArchitecture.psm1`, and `SpecInformationArchitecture.Tests.ps1`, and update `Specs/Build/Build_Toolchain.md`.
- Adopt DxUi API revision 6 (`912cb21f4ba8a0ad9cae3a5cf8f66d3c210ac58e`) and pin `.ci-engine` (`d8ace2938e23e4a325b235bb0e567d34b255af68`) across RedSalamander and its eight DxUi-linking plugins under plan H5:
  - Align `Directory.Build.props` (`NativeBuildVcpkgTriplet`) and `Build/NativeBuildPolicy.targets` (`TargetName`-scoped private SDK include paths), restore x64 and ARM64 DxUi dependencies, and update `THIRD-PARTY-NOTICES.md`.
  - Add `Common::DxUiFailureBridge` (`Common/DxUiFailureHostBridge.{h,cpp}`), `Common::DxUiFailureHost` (`Common/DxUiFailureHost.h`) wired through `ReportDxUiFailure` -> `CrashHandler::WriteExceptionDump`, and `Common::DxUiPluginFailure` (`Common/DxUiPluginFailureRegistration.h`) with `RedSalamanderPluginShutdown` / `CanUnloadNow` / `DeferredDetachRegistrationGuard`.
  - Wrap direct DxUi entry points outside `WindowHost::HandleMessage` in `DxUi::Failure::Scope`, forward `WM_SETTINGCHANGE` to `DxUi::RefreshUserSettings()`, and tear down process UI singletons (`ShutdownHostServicesUi()`, `ShutdownCommandPaletteWindow()`, `ShutdownFloatingTerminalWindow()`) before plugin/window-host shutdown and `DxUi::ShutdownAllWindowHostsForProcessExit()` so CRT exit completes without tearing down live hosts.
  - Pass all six local build profiles (`x64`/`ARM64` × `Debug`/`Release`/`ASan Debug`) with zero warnings and zero errors, x64 portable package smoke (`PluginContractTests.exe --package-smoke`), post-rebase standalone/non-activating x64 Debug suites (`standalone.crash-handling`, `selftest.compare-directories`, `standalone.plugin-contract`, `standalone.red-configure`, `viewer-sqlite.noninteractive`), formatting, member-naming, spec/changelog, and `281/281` `TestHarnessSourceContracts`/`DxUiDependency` Pester checks; hosted CI, native ARM64 runtime execution, and `WinSta0\Default` active/interactive desktop suites remain open in `Specs/Plans/WIP/DxUiApi6Adoption_2026-11-25.md`.
- File Operations can repeat Delete source for eligible same-size Move collisions across different modification dates. The decision card explains the repeat scope and names which file each age or size rule replaces or removes. Same-file aliases keep their source.
- Implement the I67 ecosystem audit remediation slices RS-01 through RS-15 across Curl rename, guarded writes, crash quarantine/selftest fault capture, directory-cache provider lifetime, swap-chain device-loss recovery, build/analyze policy, Ghostty advisory disposition, and harness contracts.
  - Normalize bound Curl rename paths once, publish committed batch rows on partial failure/cancellation using per-item mutation receipts, enforce case-insensitive overwrite/rollback guarantees, and preserve exact-case renames.
  - Persist quarantine plugin-disable choices before retiring pending crash notices, capture unexpected ordinary selftest faults in owned run artifacts without mutating the user crash folder, stage direct writers (`ViewerPE`, `Preferences`, `SessionState`, `RedConfigure`, `FileSystemMtp`), route fatal/factory failures cleanly, settle `Unpack` `Replace` as a job policy with worker-side guarded commits, tighten `SettingsStore`/`LocalFileTransaction` reparse/backup consistency, and propagate exact retained backup paths.
  - Fix `DirectoryInfoCache` provider registration generation checks and pane detach/unregister ordering, harden hosted desktop retirement and AlertOverlay/shuffle receipts, align TerminalEngine Gate0 `/Wall` without `/WX` profiles, report `build.ps1 -Analyze` actual MSBuild targets, test all four DXGI/D2D device-loss codes on `FolderView`, `NavigationView`, and `ViewerSpace`, verify Pack 4,096-binding quota refusal, record lock-bound `CVE-2024-56803` `not-affected` ancestry disposition, classify legacy `monitor.*` keys, separate released vs candidate `capabilities.json` gates, and emit `ViewerSqliteTests` profile coverage counts.
  - Locally verified Debug build (`0` warnings/errors), formatting, changelog, spec/tool inventory, `.clang-tidy` config, Release build-policy evaluation, Pester suites, standalone test EXEs, non-activating `Commands`/`CompareDirectories`/`FileOps` Curl cases, and Ghostty status observer; unlocked interactive desktop suites and hosted x64/ARM64 Release qualification remain pending.
- Offer Delete source for regular-file Move collisions from native C: to a verified independent SMB destination. Recheck both files before recycling the source, retain the source on same-file aliases or changed authority, and preserve the existing destination.
- Archive the I68 File Operations plan with collision, SMB Delete, and desktop test evidence.
- Exercise both portable launcher help calls in the compiler-free packaging fixture using the contained process mock.
- File Operations offers Delete source for eligible Native Move collisions and folder-merge
  children. It verifies both files again after consent and records confirmed source removal
  independently of destination publication.
- Reuse the matched handle information during Delete by name on an SMB share that cannot
  supply stable file IDs. Selected folders retain their checked member list, and a file or
  folder that changes kind during confirmation or traversal is refused.
- Disable incremental linking for Debug dependencies in the MSVC AddressSanitizer profile.
  The pinned OpenSSL restore uses the same full-link policy as application targets.
- File Operations can offer Delete source for a Managed Move collision when both opened files
  prove they are on different native volumes. It checks again before recycling the source and
  keeps the source when an overlapping or unqualified view makes distinctness uncertain.
- File Operations adds Replace all smaller and a same-size-and-date Delete source rule.
  The popup and decision mirror group additional choices consistently, and Issues counts
  decisions separately from confirmed results.
- Use the Windows Recycle policy for SMB Delete admission and ask once per qualified source location when a guarded Recycle confirms that its bin is unavailable. Keep oversized items and inconclusive refusals on the existing per-item path.
  Focused x64 Release checks covered both Delete executors on the registered SMB share, with explicit availability signals injected.
- Report the terminal Recycle escalation error or cancellation together with the corresponding
  mutation evidence in both Delete executors. A permanent delete with an invalid receipt
  remains indeterminate and cannot trigger a destructive retry.
- Advance the shared CI engine pin and workflow callers to d8ace293, which archives the completed ecosystem audit.
- Restore the shipped File Operations, Recycle, and identity-less delete contracts in the specs.
  Keep the proposed behavior and qualification in I68, with broader Delete source repeat and
  same-kind pathname consent awaiting owner decisions.
- Plan I68 collision rules and practical permanent deletion with proven-distinct destinations for `Delete source` (covering Managed Move, same-disk Native Move, and eligible same-share SMB Native Move), displayed source/destination revalidation, independent merge receipt aggregation, explicit arbitration of overlapping rules, and accurate outcome counts.
  - Specify provider-signaled Recycle unavailability with source-scoped two-button consent, selected-kind enforcement for path-based deletion, terminal escalation status with mutation evidence, and paired SMB and Native Move performance controls.
  - Implementation, localization, and native and live SMB qualification remain pending under I68.
- Record the I67 ecosystem audit plan for Curl rename, guarded writes, crash recovery, tooling, and exact hosted qualification.
- Make the packaged launcher wait for standalone help to complete, and check both installed WinGet aliases with bounded production help commands.
- Use nonthrowing COM owners in the single-item and batched Recycle Bin shell paths.
- Use nonthrowing WIL COM owners across the audited HRESULT and noexcept paths and their output-parameter contracts.
- Check the repository's member naming configuration and vcpkg baseline in the compiler-free PR job through the shared engine pin. Semantic Clang-Tidy remains an explicit native diagnostic.
- Report unexpected task decisions during File Operations qualification and preserve fixtures when owned workers fail to drain.
- Keep the original settings-save child diagnostics across retries and report whether a failed directory-cache read reached a registered provider.
- Route the completed I66 File Operations plan to its Done record and link the remaining provider qualification and workflow follow-ups to their current owners.
- Close the File Operations workflow plan after hosted x64 Release passed 3,071 required cases and the Release assertion probe. Preserve live FTP, SFTP and SCP Rename evidence and track the deferred Google Drive, OneDrive Business and SharePoint checks in their owning plans.
- Give the File Operations Terminal Facts, localized completion, and Issues producer tests private projection state for seeded runs. Preserve the focus assertions and record window and process identities when they fail.
- Isolate the Static-phase fixture in its own PowerShell runspace. The real R0e check still runs and later tooling tests preserve their original module identities.
- Stage the reviewed R0e source and its module imports in the Static-phase fixture so it can check report-free specification validation.
- Prepare a verified WSL package on eligible GitHub-hosted native ARM64 test runners before Commands and viewer desktop coverage. Keep the existing desktop ownership assertions and record package readiness in the lane evidence.
- Verify reviewed R0e source in compiler-free CI, wait for the full filter-bar refresh, and retain foreground and pointer owners on a live hover failure.
- Run the live ViewerSpace hover case first during broad hosted native ARM64 Commands shuffle triage while preserving the seeded order of the other cases.
- Give the host-services worker test its own Local filesystem and path so it exercises missing-viewer dispatch even when a shuffled predecessor leaves the active pane unready.
- Check the actual typed Rename-plan default and align the FTP, SFTP and SCP capability matrix with the documented path separators.
- Keep validation Git fixtures on LF when a hosted runner enables automatic CRLF conversion. The fixture sets its own line-ending policy and leaves the runner's Git configuration intact.
- Align the hosted desktop source-contract check with the observation-only hidden WSL state while preserving the exact foreground refusal and process-diagnostics checks.
- Fix a bulk FTP Rename hang on saved connections and enable File Operations Batch Rename and Change Case for configured FTP, SFTP and SCP folders. The server route rechecks each source and proposed sibling and reports per-row outcomes through the existing File Operations task.
- Run the live ViewerSpace hover regression at the start of the prepared hosted ARM64 Commands entry and verify real pointer ownership for each tooltip sample.
- Let a hidden WSL console settle within the existing hosted ARM64 startup observation window.
- Apply the verified hosted ARM64 desktop retirement check after a test failure and preserve the native exit status.
- Add authenticated FTP and SCP provider Rename checks for an occupied sibling, a free name, exact payload readback and verified cleanup.
- Fix hosted ARM64 desktop retirement when a verified Windows Subsystem for Linux updater is foreground after the native test process exits.
- Route Shift+Tab, Ctrl+Tab and the modeless key guard through each overlay's owned keyboard state during nonactivating tests.
- Require stable Preferences Keyboard Assign setup and fresh UI Automation after the dialog reopens. Describe the published FolderView paint checkpoints in the performance validation spec.
- Document the separate instrumented ASan Debug triplets in the vcpkg installer help, with the supported restore options.
- Route the nonactivating File Operations popup shortcut fixture through its owned Ctrl and Alt key messages, and verify that releasing those modifiers restores plain Space.
- Give the Preferences Keyboard Assign fixture a deterministic shortcut baseline and diagnose setup failures. Verify that Pack round-trip checks reopen the exact published archive before reading its payload.
- Make the FolderView warm-quiescence fixture observe an actual queued paint timer at both sampling checkpoints and verify that it renders before the helper returns.
- Capture the FolderView filter and Hide Selected focus-repair reasons at the first matching completed enumeration while verifying the settled focus and selection separately.
- Run private settings-save child fixtures in their nonactivating host, including the real session-end message path.
- Keep ambient mouse movement out of non-activating ViewerSpace lifecycle captures while verifying the ordinary Done bitmap.
- Settle the preceding gesture before measuring boundary scroll paints in the FolderView self-test.
- Preserve the settings save history when a Preferences self-test restores its previous settings file.
- Establish menu-bar visibility before the Commands test checks live top-level menu geometry.
- Check retained disclosure identity at the existing scroll position in the File Operations focus self-test.
- Use the three required GitHub Actions checks on the exact PR head for native candidate admission.
- Stabilize the ViewerSpace cache-hover test by establishing an idle frame before sampling pointer input.
- Exercise one checked Keep Both choice across three matching collisions in a 1,000-file copy, and verify that a hidden conflict keeps its decision and leaves the main window focused for one minute.
- Keep the RedHome convergence links valid across plan archival.
- Exercise mixed Native and Managed Move with Local and SMB destinations on the same live fixture.
- Read the canonical isolated settings file and verify both popup placements through the File Operations throughput restart self-test.
- Exercise the scheduled Rename mutation handoff in the dense File Operations result reducer self-test.
- Correct the File Operations walkthrough fixtures for Delete item rates, mixed-state footer wrapping, Preparing elapsed time, known Copy progress, and queue-paused card layout.
- Verify that Copy and Cut on a virtual selection preserve the existing Windows clipboard and explain why file-drop data needs a local selection.
- Verify the exact private ViewerWeb document URL after the browser controller starts and report startup and navigation failures separately.
- Include the Windows and COM prerequisites directly in the standalone Viewer PE test runner for the standard preprocessor build.
- Verify that hosted vcpkg cache keys include the instrumented triplet definitions and their toolchain inputs.
- Update the portable third-party notice inventory to match the pinned dependencies and runtimes.
- Resolve the embedded Terminal accessibility root through the bounded UI Automation client and release it before closing the fixture.
- Verify that one pre-publication Move decision covers Mark of the Web, a named stream, and simulated extended attribute loss.
- Declare the Windows Shell APIs used by the icon cache and host command-line parser explicitly.
- Build ASan Debug with separate instrumented dependency triplets and matching STL annotations in RedSalamander and DxUi.
- Verify that the virtual-pane Move folder picker sends the selected source to the chosen Windows folder and preserves Copy-only consent.
- Verify the portable ZIP test-surface setting through the common MSBuild arguments and the normal build invocation.
- Add a manual paired benchmark for the native Local and Dummy bridge small-file Copy paths.
- Check the separate Pack cleanup paths for regular files and exact directory trees.
- Show the current Queue/Parallel default in Copy and Move with Options when the queue is empty. Apply a different Start choice to that task.
- Enable the standard MSVC preprocessor and shared Windows header definitions for first-party C++ builds.
- Verify exact SMB Rename through the legacy no-replace API and record live handle samples for one and 100 items.
- Report the source as retained when scheduled Rename is canceled before dispatch, with live SMB coverage for cancellation and mixed Recycle.
- Add `build.ps1 -Analyze` for isolated first-party MSVC diagnostics without replacing ordinary build receipts.
- Align the HWND render-target source checks with the shared factory, target and brush's nonthrowing COM ownership.
- Fix guarded settings recovery record publication and make the publication contexts and settings tests compatible with the strict MSVC warning profile.
- Document which File Operations actions remain available while a task stops.
- Update source checks for self-test failure routing, the production crash probes, and guarded settings recovery.
- Require a complete zero-warning MSBuild summary in both native build console modes.
- Verify that canceling a queued Copy-only Cut preserves the Cut sequence and the task order.
- Wait for the expanded Completed card to paint before checking its File Operations actions.
- Read Compare Directories edit and command-button accessibility properties through the owned options window during baseline and open/close checks.
- Close Batch Rename and navigate away from the test folder before removing it so later Commands cases can restore the pane.
- Verify that ASan Debug links Curl from the instrumented vcpkg triplet on x64 and ARM64.
- Document the internal MSVC analysis output validator in the tooling inventory map.
- Pack and Unpack protect approved Local source revisions from overlapping content writes. A source that fails the revision read stays in place, and Pack keeps its prior archive.
- Pack with Delete after now confirms and removes verified local directory trees after complete ZIP or 7z publication. Pack rechecks every approved member and keeps unproved originals.
- Guard settings, viewer exports, file-list reports and local archive outputs against competing changes.
  - Recover interrupted settings replacements on cold start and retain any competing canonical file.
  - Prefer the completed canonical publication if it appears during a live profile lookup.
  - Carry the accepted destination version through staging and publish the completed file without replacing a competing creation.
  - Restore the previous file only into a vacant destination and report a retained recovery sibling.
  - Keep WIC encoding on the owned staging handle and retain the existing cancellation, skip and source-retention rules.
- Protect settings publication and keep the newest ten owned crash reports.
  - Preserve a competing first creation and recheck the accepted settings revision at both rename paths.
  - Use an unversioned Release settings profile and retain the previous versioned file for migration.
  - Keep the associated crash sidecars and preserve legacy and unrelated reports.
  - Leave pending notices and plugin recovery available for interactive startup after a self-test.
  - Route fatal entry points through one local dump writer and offer the dump folder and plugin recovery in one restart dialog.
- Apply the shared WIL warning scope to the remaining active product and test includes, use nonthrowing COM ownership for file-system route queries, Change Case and bar rendering, and configure Clang-Tidy for private and protected member names.
- Tell users when Pack created the full archive and kept their originals. Use the same worker-prepared
  source inventory for stored ZIP and 7z.
- Keep Commands crash case evidence when Windows gives a newly written trace a coarse timestamp.
  The runner compares the same guarded trace path before launch and after containment closes.
- Show one File Operations question when a transfer will lose both EFS encryption and sparse allocation.
- Expose the pinned shared scope options through both root test commands, preserve the single-profile and interactive compatibility paths, and classify the plugin fixture README as CI prose.
- Add root restore, Release packaging and WinGet generation for both architectures. Default dependency installation to x64, use the canonical package directory for root packaging and hosted production, and preserve legacy package and manifest entry points.
- Add an SMB Rename self-test for a changed parent and same-name files in neighboring folders.
- Restore compiler-free qualification checks for the shared PrePush fixture, offline RedMonitor client, Static validation, vcpkg process ownership, and WinGet rendering. Record the separate I66 desktop and hosted Release evidence.
- Keep the last observed Commands case boundary in qualification logs when the native process
  ends unexpectedly and its run archive is unavailable.
- Allow the four standalone viewer desktop checks to run from an exact Release or Debug build
  without repeating unrelated suites. The checks keep the existing desktop lease and report
  filtered results.
- Verify that Batch Rename and Change Case show an unsupported-operation warning on SFTP while F2 can still rename individual files and folders.
- Verify mixed Local and Samba Move on a live share that provides source facts without exact item identity.
- Fix heap corruption during parallel Local Delete by giving the scheduler's reserve worker its own
  item paths and progress context. The nested-delete test verifies one successful completion per
  selected root and supports a focused run without taking desktop input.
- Run the same guidance, tool inventory and specification validation from the root command and compiler-free PR CI, after the existing product audits.
- Include the ViewerWeb licenses and jsoneditor NOTICE in the portable package through the shared runtime manifest.
- Use the shared run-evidence contract name and Measurements/TestRuns for new curated runs. Validate and compare both archive roots while retaining historical paths and byte identities.
- Adopt the shared native build profile reference in the root development guidance.
- Document ownership of prototype and tool guidance, and align the root callback exception rule with the existing typed handling and fatal allocation policy.
- Organize the RedSalamander specification catalog under the common authority, workflow, domain, and validation headings. Keep the plan-history and pinned-path rules in the catalog.
- Share the vcpkg manifest arguments with the pinned CI engine while keeping the existing storage, ARM64 port overlay, custom triplets and explicit registry option.
  Focused parity and installer safety fixtures pass. The native qualification operator owns clean restore.
- Share hosted MSVC setup and ordinary Affected planning while retaining the contained installer, timeout, canonical build scope and archived evidence.
- Add a live Windows SMB mixed Move check that verifies a Local Native item, an SMB Managed item, both destination payloads and fixture cleanup in one task.
- Index all completed plans and adopt the shared WIP bullet format while preserving plan ranks and ownership.
  The protected-history guard admits the new Done index and continues to require exact admission of new plan files.
- Route RedSalamander performance and resource requirements through a Core contract with links to the existing budget and test owners.
- Make cancellation deterministic during the large Local selection counting selftest.
- Resolve the exact focused pending-decision disclosure after repaint in the File Operations pointer test.
- Match the shared Copilot pointer and document explicit desktop agreement, owned windows and the existing focus-restoration policy.
- Add the root `test.ps1` command for affected and full local testing. Preserve `Test-Changes.ps1` as a compatibility command and pin the shared engine with ordered scope fallbacks. Use the shared scope manifest for unattended Full and PrePush, with cross-build-only profiles and archive-bound suite reports. Preserve canonical artifact re-attestation and compatibility commands.
- Remove the unused schema reader left by the Monitor Preferences test retirement so test-enabled Release builds meet the zero-warning requirement.
- Fix OneDrive Personal Copy when Graph returns an upload session on its Microsoft consumer content origin. Keep the existing transport and credential controls.
- Enable scheduled same-folder SFTP Rename with a fresh destination check and verify file, case-only and folder Rename in the approved live test sandbox.
- Reconcile Release source checks with Monitor retirement, typed Graph upload validation, Preferences focus coverage, the hidden live Rename fixture and the retired PR workflow query.
- Record the passing I66 non-interactive x64 Release PrePush and the remaining desktop, live-provider, archive and hosted native gates in the shared checklist.
- Exercise the guarded Recycle refusal and exact-item Skip against a configured SMB test fixture.
- Align the User Guide and Main Window shortcut summary with the current Move, Rename, New Folder and Delete workflows.
- Adopt the pinned shared build console and compiler-free tooling for RedSalamander.
  - Validate guidance and inventories from the same entry point as pull request CI.
  - Verify the pinned RedMonitor SDK commands before checking or updating the vendored client.
  - Keep the native PrePush obligation local and retire the old PR delegation code.
  - Reuse default MSVC toolset discovery and atomically publish pinned vcpkg overlay files through the shared engine.
  - Align agent guidance and editor discovery and add the product capability record.
- Measure active popup sampling with a Local Copy held in Stopping and record the matched Release heap comparison.
- Describe Change Case discovery and the shared scheduled Rename execution and results in the guides.
- Verify the actual host credential prompt and continued popup sampling with a running Copy peer.
- Restore the Change Case documentation capture through the guarded gallery entry point. The capture uses the production prompt and closes it after taking the screenshot.
- Clarify ZIP and 7z Pack, ZIP Unpack, and background archive processing in the User Guide.
- RedMonitor owns its settings profile and exposes **File > Open Settings File**. RedSalamander Preferences now edits only its own settings, including the existing Advanced file link.
- Run the changelog commands from the pinned shared CI engine (convergence CV-5-02). `Tools/Test-Changelog.ps1`,
  `Fold-Changelog.ps1`, `Submit-ChangelogFold.ps1`, `Test-ChangelogWorkflow.ps1` and the new `Release-Changelog.ps1`
  are now copies of the engine's shims (`Templates/Project/Tools` at `f965c79`): the same names and parameters, running
  the engine implementation in `.ci-engine`, and refusing with one message when that checkout is missing, at another
  commit or changed. `Tools/Modules/Documentation/Changelog.psm1` is removed; the engine implementation keeps this
  repository's refusal of two pending fragments with the same text and adds DxUi's checks (a Git error while reading
  the base fails `-Base`; a reused fold branch must be the exact fold; the exact release transition is accepted). The
  scoped-testing fixture gets its own manifest and `.ci-engine` clone; the tool inventory, the normative-consistency
  anchors and `Specs/Core/Core_Changes.md` follow. Tooling-only; native runtime coverage is unchanged.
- Document the fixed queued destination and available ZIP and 7z Pack options.
- Disable Batch Rename and Change Case on providers without scheduled Rename support and explain direct shortcut refusals in the pane.
- Verify live Samba Copy and Move for both folder and individual-file selections.
- Verify that scheduled Rename leaves the source and unrelated files untouched when an SMB endpoint lacks exact file identity.
- Recognize the reviewed Batch Rename fixture in the R0e paired diagnostic. The fixture checks duplicate and distinct physical sources before the timed section. Both sides still require a matching reviewed fixture and the same workload and timing gates.
- Verify that ZIP and 7z Pack retain directory selections when Delete after cannot prove the complete cleanup set.
- Corrected the File Operations regression checks for queued Pack publication, retained archive cleanup and duplicate Batch Rename identities.
- Verify that File Operations keeps the active progress cadence when another Copy waits for credentials.
- Run Unpack in File Operations so the panes stay usable during extraction. Cancel keeps entries already published and leaves the selected archives in place.
- Verify the shared Batch Rename and Change Case task results on a registered Windows SMB fixture with exact file identity.
- Run Pack in File Operations so the panes stay responsive while ZIP and 7z archives are being written. Cancel before publication keeps the previous archive and the original files.
- Verify the Create Folder worker honors its original parent after the pane navigates elsewhere during preparation.
- Preserve the previous ZIP or 7z archive if Pack fails to publish its completed output.
- Route RedSalamander build and performance guidance to the verified shared RedHome skills.
- Verify process timeout cleanup with the PID from the launcher so the test works when the child has not reached its script before the deadline.
- Document the hosted runtime-only vcpkg environment, SDK admission order, and the contained copied-module fixture already covered by RedSalamander tooling checks.
- Microsoft Drive Rename preserves an observed occupant, sends the source revision with its rename request, and reports the per-item result to both single-item and batch callers.
- Google Drive Rename now refuses occupied names, including existing duplicates, without merging folders or trashing another file.
- Record the focused Create Folder worker evidence and the remaining I66 delivery gates.
- Record the Windows SMB x64 Release Rename qualification, including occupied-name and watcher refusal, exact case and batch cleanup. Refresh the I66 checklist with the merged repeat and Completed checks and the remaining validation.
- Unpack keeps the selected archives when skipping existing files leaves requested entries unextracted, even when delete-after is selected.
- Unpack keeps replaced or changed archives when Delete after checks the original selection again.
- Set a custom bandwidth limit directly in Copy with Options and Move with Options using the same editor as a running task.
- Offer Skip item when a staged Move discovers sensitive metadata loss. Keep the original and occupied destination and retire the unpublished stage.
- Check the typed File Operations admission default at runtime and verify that the Stopping card keeps its history while the running total uses the active peer rate.
- Release validation recognizes the reviewed File Operations provider matrix and verifies that every refused loopback share probe fails its case.
- Record current File Operations merge and qualification evidence in the I66 checklist.
- Route single-item inline Rename through a provider witness for same-parent free names. The Dummy provider exercises observed collisions, exact spelling, cancellation and stale source refusal.
- Pack creates the archive and keeps all originals when it cannot verify the exact contents of a selected folder for Delete after.
- Pack keeps the selected originals when it leaves any item out of the archive, even when delete-after is selected.
- Pack checks the approved regular files again before Delete after and keeps a source that changed.
- Queue overlapping File Operations automatically when concurrent execution is unavailable. Parallel still asks when the user can choose to run both tasks.
- Support same-folder F2 Rename for qualified OneDrive Personal files and folders.
  Capture the selected item, parent and revision, refuse an observed occupant
  before dispatch, and verify exact spelling and publication. The dedicated
  live test also verified Recycle and preserved contents.
- Cover the single confirmation and retained original for a Move with both a native item and a Copy-only item.
- Verify metadata process exit on the launcher-held handle so a reused process ID cannot fail the check.
- Verify that a path-length error during Move cleanup keeps the published copy and offers Skip without Retry. Keep retry coverage for sharing, access and disk-full failures.
- Combine permanent deletion and the possible-leftover warning for a fully identified Leftover Cleanup selection. Cancel preserves the checked items, and a changed selection stops the combined request.
- Keep the original when a Move discovers lost security metadata after publishing its copy. Preserve the destination result and report the retention reason in Issues.
- Record File Operations overlap, Create Folder and Rename qualification in the I66 checklist and ingress table.
- Update the I66 checklist with the merged Create Folder, Copy links, credential progress, and Leftover Cleanup changes and record the remaining qualification gates.
- Record the merged OneDrive Personal inline Rename, combined x64 Debug checks,
  and the approved SFTP read-only fixture pass in the I66 checklist.
- Record the landed I66 Preferences, cleanup, and provider checks alongside the remaining qualification.
- Advance the I66 checklist through the merged Copy-only Move and archive exit
  checks and record the OneDrive fixture preflight and retained broad run.
- Record I66 merges, focused verification and outstanding Release and provider gates.
- Align File Operations regression checks with worker-side Create Folder names and explicit queue wait telemetry. Audit the named hidden fixture owners with visible and wrong-path controls.
- Verify that Create Folder offers its selected suggestion from the displayed
  listing while the same provider has a delayed directory read. The owned
  fixture verifies the worker creates and refreshes the numbered sibling.
- Create folders on a queued File Operations worker. The task validates the captured location, checks for cancellation and reports completion against that location.
- Create Folder opens without waiting for a provider listing. The worker resolves numbered names and creates the folder in the captured location.
- Refuse a confirmed Copy-only or mixed Move if a source or destination provider root changes before preparation. Keep the originals and leave the destination untouched.
- Cover Copy-only Move while its destination gains content proof during preparation.
  The owned route keeps the admitted Copy-only decision, preserves the source and
  publishes verified destination bytes without showing a second question.
- File Operations Preferences keyboard coverage now checks the Copy links control when tabbing between the decision-mirror toggle and Parallel transfers in either direction.
- File Operations Preferences now enables Apply and saves changes to Copy links when it is the only edited setting.
- Choose whether Copy preserves or skips link objects in File Operations Preferences. Existing settings continue to inherit the provider policy, and each Copy with Options can override the default.
- Paste reads the file list, drop effect and Cut sequence together. If the clipboard changes before a Move can start, the files stay in place and the newer clipboard contents are preserved.
- Corrected the Release self-test to count Completed badges when problem cards are visible.
- Pack and Unpack now respect an accepted application or window close before opening their options or starting archive work.
- Pack and Unpack shows the possible-leftover warning in the same Delete after confirmation for regular files.
- Record the deferred DxUi API 6 receiving plan, including pinned restore, rollback, and RedSalamander-owned qualification.
- Report FTP, SFTP and SCP Rename completion from the provider's mutation facts. Preserve a retained rollback sibling in the result even if the primary rename reply is lost.
- Validate the Commands UI attribution switches independently of checkout paths, including directories named Repeat or Shuffle.
- Allow the pinned Zig toolchain archive to finish over slow, sustained connections on hosted runners. The archive has a separate transfer deadline and minimum rate. The lock continues to require the exact archive and executable hashes.
- Restart File Operations rate measurement after blocking decisions and live-output waits even when the popup missed both transitions. Preserve graph history during waits and stopping, and compute the footer ETA from running transfers. Add deterministic missed-wait and stopping checks. I66 keeps credential waits, remaining presentation parity, and paired performance evidence open.
- Use one Apply to all checkbox for eligible File Operations conflict choices on the task card and pane mirror. The label explains when only Skip can repeat.
- Ask once before permanently deleting selected items whose file system says it cannot recycle them. A mixed selection keeps
  the Recycle route for its other items and leaves the whole selection unchanged on Cancel.
- Remember the File Operations popup's Queue or Parallel default across restarts. The Start option in a task's own dialog applies to that task.
- File Operations reports elapsed time during preparation. Final checks for a queued folder deletion start their own timer once the task gets its turn.
- Use Local Recycle batching from the context menu, Find and Viewer. Preserve each command's confirmation and per-item results.
  The I66 checklist tracks the focused route comparison and the remaining Recycle availability work.
- Add a focused live SMB check for exact Rename, stored spelling, occupied destinations and blocking handles.
- Open or hide the existing File Operations Issues pane directly from the popup Options menu. The menu shows whether the pane is open.
- Explain ViewerSpace Recycle, Copy-only Move, read-only name collisions, and Cancel all with localized task and prompt text. Keep Move's folder-picker destination on Windows and block unrepresentable pane clipboard Copy and Cut. Route same-folder Ctrl+drag Copy to the safe sibling-copy path. Remove Retry for path-length failures and use Move with Options for Shift+F6. Add focused consent, drop, and conflict regression checks. The I66 checklist tracks native validation and the remaining routes.
- Record which I66 File Operations changes have landed, which focused tests passed, and which implementation and qualification gates remain open.
- File Operations checks the original and requested spelling after a failed case-only rename. It also uses the legacy rename call when Windows reports that the extended information class is unimplemented.
- Run the focused FolderView drop-integrity checks in the marked sandbox without taking desktop focus. The broad Commands suite retains its interactive test window.
- Show when a File Operations task is waiting for credentials. Keep that wait out of speed, stall and ETA calculations while other transfers continue to report progress.
- Keep Create Folder on the provider and folder shown when its name prompt opens. Report a rejected name or route with its
  own failure and refuse to create a folder once the window or application has accepted a close.
- Let F2 rename files and folders on eligible Local and SMB paths without exact file IDs. Preserve an occupied name and keep
  the existing item when choosing Keep both. Stop without retry when the rename outcome cannot be verified.
- Keep failed, partial, uncertain and warning tasks visible when clearing the Completed group. Clean successes and cancellations still share the collapsible group, and Clear completed preserves interrupted Move recovery notices.
- Pause all now includes tasks still preparing or waiting in the queue. Resume all releases the pauses set by Pause all and preserves individual pauses.
- Release every exact Batch Rename source handle after preflight. Rebind each row against its captured identity and preflight kind so a child's rename handle cannot block a later parent rename. Add a sharing-mode witness to the existing post-preflight test. Live SMB behavior, legacy protocol fallback, and case-only hops remain I66 qualification work.
- Share the File Operations speed presets across Preferences, start options and running tasks. The list includes 500 MiB/s and 1 GiB/s, and Custom uses IEC examples while preserving the saved values and accepted input spellings.
- Keep residual-build query provenance and RuntimeOnly binding aligned with the scripted vcpkg contract.
- Run the representative copied-module BuildConsole fixture in a contained no-window child using the runner's PowerShell executable, preserving its assertions while preventing duplicate module paths from breaking later Pester name lookups.
- File Operations ancestry marker-proof cleanup now enumerates both the original nearest control ancestor and the materialized Copy parent through the canonical extended Win32 path helper, retaining fail-closed marker/error checks with cohort, parent-role, error-value and path-length diagnostics. For `deep32-missing8`, its eight absent parents remain absent throughout all timed measurements and are created only afterward for the untimed real Copy witness; the final leaf remains absent before Copy. A focused Debug attempt preserved the original conflict-prompt wait in a sealed pre-retirement snapshot; exact owner-job closure later retired the process, while its run remains retained/incomplete without a canonical archive or native verdict. This fixture-only correction does not change production prompt policy. Compiler-free checks, focused native Debug/Release, paired ReFS/NTFS evidence and broader Full qualification remain pending.
- Specify the target File Operations workflow and shared plugin contract in I66. Deliver Rename to a free name before expanding Replace, with the existing Curl destination probe and its documented race. Define the pre-enqueue Copy-only Move question, one repeat control, scoped delete consent, truthful results, and acceptance scenarios. Record implementation stop conditions and keep the source study. Documentation validation uses `Tools/Get-SpecInventory.ps1 -FailOnFindings -NoReports` and `Tools/Test-Changelog.ps1`. Implementation and provider qualification remain pending.
- Keep Terminal and Floodgate source contracts strict across formatter-only spacing, read the three moved project skills from their canonical `.agents` paths, and correct the manual native workflow's documented Normal (CI) default while retaining explicit Full qualification.
- Preserve the completed-task Dismiss failure snapshot and distinguish original native self-test launches, case inventory, classification, stream drain, containment close and hosted boundary retirement in console diagnostics. Strict identity getters retain ordinary errors and fatal aggregate branches; diagnostic failures preserve earlier errors through owned cleanup. These observations do not change assertions or deadlines or identify a foreign Terminal's creator. All 39 focused pure diagnostic controls passed; broader affected tooling and native qualification remain pending.
- Restore pinned vcpkg packages through the repository installer before native compilation.
- Restored the SDK include order for RedConfigure and its tests on x64 and ARM64.
  `objidl.h` now precedes `XmlLite.h` in a separate include block so clang-format
  preserves the COM declarations that `XmlLite.h` needs.
- Fix Release qualification checks for moved skills, formatter output and File Operations conflict waits.
- Bind public builds and receipt metadata queries to verified pinned vcpkg integration and prepared platform dependencies. Avoid a duplicate bundled-root install, preserve SDK override checks, keep generated compiler paths free of ambient flags, and report missing preparation clearly. Broader tooling and native qualification remain pending.
- Retain the actual private conflict-wait control, decision, awaiting state, wait count and cap, infinite-wait count, and quiet budget when its existing assertion fails after the owned worker joins. The failure-only diagnostic preserves every wait, event, deadline and assertion; native qualification remains pending.
- Select Windows Console Host for new consoles in hosted native ARM64 test roles and retain both verified delegation settings in the lane's evidence.
- Keep the File Operations traversal policy source guard stable across formatting while retaining every ceiling and shared reservation and consumer assertion. Source-only comparisons reproduce the stale witness and verify the correction; native qualification remains pending.
- Isolate destructive popup-shutdown and strict-empty clipboard-ready File Operations fixtures in private real owners, preserve shared retained history, and route selftest completions by their actual owner. Add retained-path and colliding-ID admission-boundary coverage, align the source guard with the private owner-to-popup chain, and classify only the exact hidden fixture parents in the Win32 audit with visible/wrong-path rejection controls; native qualification remains pending.
- Clear File Operations rate and ETA through the existing reducer before entering the slow waiting cadence, so pausing a Copy does not start a delayed graph animation on the first one-second tick. Extend the real Copy cadence case with a fresh nonzero-rate pause alignment while retaining its timing and repaint limits; native and performance qualification remain pending.
- Build each native target with its declared vcpkg libraries and stage its runtime DLLs from the shared dependency manifest.
- Keep build-console checks in an existing active runner context or an owned standalone archived run, preserving original assertions, shared fixture compatibility and primary/fatal archive errors. Add focused lifecycle coverage; broader merged-source qualification remains pending.
- Converged part of the specifications with every RedSalamanders repository (convergence CV-6-03): the common
  `Build_UnifiedCI.md` skeleton, dated names for the two undated active plans
  (`FileSystem_GoogleDrivePluginPlan_2026-03-08.md`, `Win32_Inventory_2026-05-18.md`), the four common plan statuses
  (the unused `DRAFT` label is retired), the common CODEOWNERS file, and a RedMonitor consumer contract that keeps only
  RedSalamander's adapter facts and links to RedMonitor's. Rules moved unchanged; no behavior, build input or test
  changed. Validated with `Tools/Get-SpecInventory.ps1 -FailOnFindings -NoReports`, the specification Pester
  contracts and `Tools/Test-Changelog.ps1`.
- Converged the root files with every RedSalamanders repository (convergence CV-6-03, owner decision D18 and the
  B-12 default): `LICENSE.txt` is now only the common MIT text, and its third-party list moves verbatim to
  `THIRD-PARTY-NOTICES.md`, which also names the shipped components the list predates. The portable ZIP builder
  copies the notices file beside `LICENSE.txt` and fails without it. The common `CONTRIBUTING.md`, pull request
  template and `.vsconfig` are added; the template's RedSalamander item names move to `CONTRIBUTING.md`. Validated
  with `Tools/Get-SpecInventory.ps1 -FailOnFindings -NoReports` and `Tools/Test-Changelog.ps1`; native packaging runs
  in main qualification.
- Moved the shared CI engine pin from `a094b2e` to `f965c79`, engine `main` today, with `Update-ProjectPin.ps1`:
  `.ci/project.json` and the workflow callers name the same full commit. This is this repository's step of the
  `RedHome` convergence wave (CV-4-04, CV-4-05) that puts every repository on one engine commit. Between the two
  commits the engine adds the shared changelog commands with their product shim templates (CV-5-01, CV-5-02) and the
  harness exclusions, and changes no workflow template. The pin also adds the agent harness paths `.codex/**`,
  `.github/agents/**`, `.github/copilot-instructions.md` to the prose exclusions, so editing them no longer changes
  native inputs (CV-6-01). Compiler-free checks pass; native qualification runs on `main` after merge.
- The DxUi restore prepares a complete vcpkg checkout before it runs the pinned DxUi `vcpkg-install.ps1`. That
  installer (pin `7fb2ab71`) clones vcpkg with `--filter=blob:none`, and vcpkg 2026-07-27 extracts each versioned
  port with `git read-tree` and `git checkout-index` in an environment holding only `GIT_INDEX_FILE`, where Git
  resolves no host. Since upstream microsoft/vcpkg de36db0455 (2026-11-18) moved `vcpkg-cmake` past the baseline's
  tree, every fresh restore failed with "Could not resolve host: github.com" for a promisor object. The new
  `Tools/Modules/Build/VcpkgToolCheckout.psm1`, the same file in every DxUi consumer, clones
  `<output>/vcpkg-tool` completely at the pinned source's `vcpkg-tool.json` commit, completes an earlier partial
  or shallow clone in place, refuses another repository and deletes nothing. The installer then reuses that
  checkout. The restore runs the helper in the same contained, logged child process as the installer, and now
  requires `vcpkg-tool.json` in the sparse DxUi checkout. RedSalamander's own vcpkg checkout was already a
  complete clone. `Tools/Tests/VcpkgToolCheckout.Tests.ps1` covers a fresh and a repeated clone, the completed
  partial clone (with the failing state as a negative control), the refusals, an offline extraction of an older
  port tree with lazy fetch disabled, and the restore's own command composition with paths that need quoting.
  The native compile is proved by the post-merge qualification (D21).
- Skill packages no longer carry Codex UI metadata (`RedHome` convergence step CV-2-11, register A-11 decided
  "none"): the three `agents/openai.yaml` files of `red-salamander-crash-forensics`, `build-preferences-pages` and
  `tooling-governance` are removed. Nothing in the repository reads them; historical run records keep their copies.
  The 11 project skills move from `.github/skills/` to `.agents/skills/`, the skill folder of every RedSalamanders
  repository and the one Codex, Antigravity and Copilot read (CV-2-09, register A-09), and drop their
  `metadata.author` and `metadata.version` keys so front matter is `name` and `description` only (A-10). `AGENTS.md`,
  `Specs/Testing/Testing_AgentGuidance.md`, the `Specs/NormativeConsistency.json` anchors, two active plans and the
  default guidance roots of `Tools/Tests/DocumentationDriftContracts.Tests.ps1` follow the move.
  `red-salamander-crash-forensics`, `cpp-build` and `tooling-governance` now say when to use them ("Use when ...",
  CV-2-13), so every skill description says what the skill does and then when to use it.
  `AGENTS.md` shrinks from 27,411 to about 22,300 bytes, below the 24,000-byte limit past which Antigravity
  truncates a rule file (CV-3-08). The solution layout moves into the `cpp-build` skill; the screenshot, test-path,
  resource-placeholder and posted-payload guards keep a one-paragraph rule each and link to their owners
  (`Testing_SelfTests.md`, `Core_Localization.md`, `async-threading`), which gain the three details they lacked.
  Dependabot now also ignores `RedSalamanders/.github/*`, the name it gives each reusable engine workflow, so it
  stops proposing one caller bump at a time (CV-4-02, the line the other five repositories already have);
  `HistoricalTerminalProfile.Tests.ps1` and `Testing_ToolingGovernance.md` expect both ignore names. No C++,
  MSBuild or product input changes, so nothing compiles differently.
- Made the shared root `format.ps1` RedSalamander's format command (step CV-6-05 of the `RedHome` convergence
  plan; register rows D-02, D-05, D-06 and E-02). It takes clang-format 22.1.3 from `Install-CiFormatter` in the
  pinned `.ci-engine` (cached under `.build/shared-format`), covers the files CI formats (the eight C and C++
  extensions under the `formatRoots` of `.ci/project.json`, minus its `formatExclude`, tracked or new and not
  ignored), formats by default and verifies with `-Check`. The repository's own pin and installer are removed:
  `Build/clang-format.json`, `Tools/Install-ClangFormat.ps1`, `Tools/Modules/Build/ClangFormat.psm1` and its
  `Tools/Tests/ClangFormat.Tests.ps1`. `format-all.ps1` stays for one release as a deprecated wrapper that runs
  `format.ps1`, maps `-WhatIf` to `format.ps1 -Check` and refuses a `-RepositoryRoot` other than its own checkout.
  The tool inventory, validation-impact rules, `Tools/README.md`, `Build_Toolchain.md`, the shared-helper and
  tooling-governance specs and the focused tests follow; the new fixture tests use the owned formatter probe and
  download nothing.
  The 115 C and C++ files that drifted from the repository style since they were last formatted are formatted,
  so `format.ps1 -Check` passes. 90 change in whitespace only. In the other 25, the style also sorts includes
  inside their existing blocks (20 files), adds namespace-closing comments (4) and splits one wide string
  literal into two adjacent literals (1); none changes behavior, and the six build profiles prove the include
  order.
- `.gitattributes` and `.gitignore` start with the common blocks that every RedSalamanders repository now
  shares, and `.editorconfig` is the shared file. The `.gitattributes` block stores text with LF and checks out
  C and C++ sources, PowerShell, and Visual Studio files with CRLF and Markdown, JSON, and YAML with LF; the
  repository's own lines follow it unchanged and still take precedence. No tracked file needs renormalizing:
  every file with CRLF or mixed line endings in the index is already `-text`.
  This is step CV-6-05 of the `RedHome` convergence plan (register D-03, D-04, and the `.editorconfig` part of B-12).
- Aligned agent guidance with the other RedSalamanders repositories (convergence step 1, planned in `RedHome`):
  `CLAUDE.md` is the same thin pointer to `AGENTS.md` in every repository and `.claude/settings.json` enables the
  shared `redhome` Claude Code skill plugin from the `RedHome` marketplace. The active
  `Core_HResultStatusFormattingCleanup` plan cites the shared skill references at their `RedHome` paths. No build,
  test or product input changes.
- Consolidated the shared `improve`, `compiler-warnings`, `cpp-modern-style`, `error-handling`, `localization`,
  `wil-raii`, and `yyjson` agent skills into the organization `RedHome` repository, retaining the twelve
  RedSalamander-specific skills and validating with `Tools/Get-SpecInventory.ps1 -FailOnFindings`,
  `DocumentationDriftContracts.Tests.ps1`, and `Tools/Test-Changelog.ps1` (documentation/tooling only; native
  qualification unchanged).
  Shared-skill discovery names `../RedHome/AGENTS.md`, the package directory, and the clone URL while preserving
  local product authority; the SettingsStore overview now reflects its JSON/JSON5 persistence contract.
- Sample hosted original-foreground focus from the documented foreground queue and validate immutable original/focus identities before acquisition and restoration. Refuse unsupported cross-owner write admission and recheck the Default desktop before the single saved-original request, retaining the existing waits and owned-window assertions. Affected managed controls pass; native console/ARM compatibility, historical error-87 cause and new-head qualification remain pending.
- Keep SDK preparation routing fixtures beneath their owned test workspace so hosted machines without a developer Z: drive execute the same sixty combinations and inherited-override checks.
- Refresh a cached shared process policy after restoring the pinned CI engine in the same PowerShell session, retain unchanged imports, and explain missing engine preparation before starting a child process.
- Improve File Operations reliability for queued and folder operations, harden copy/move rollback, cross-root identity and source-retention checks, correct navigation focus and DPI layout, and clarify localized Delete Source guidance; strengthen Windows build selection, cleanup, and hosted-test evidence handling. Align native FileOps guards with recovered-mismatch occupant preservation and localized managed-source-retention control flow. Add report-free specification validation, privacy-safe refusal/clipboard and process-attribution diagnostics, deterministic drive-menu and ViewerSpace capacity fixtures, guarded popup/menu fixture prerequisites, bounded cadence diagnostics and retained-rate controls with archived selected Debug/Release observations, and a fixed test-only hosted UI-attribution campaign with architecture selection, strict clean-quarantine admission through the canonical runner facade and independently archived case evidence. Bind nondefault diagnostic timeouts from one trusted producer value to both child invocation and strict archived-plan verification while preserving the default timeout for existing callers. Preserve captured process-instance diagnostics at hosted stock-preparation refusal without widening foreground or close authority. Route background dependency and sanitized SDK/MSBuild children through captured no-window execution and bind their full behavioral dependency closure into receipts and cache identities. Bound managed bootstrapper fixture paths and retain original installer outcomes and logs before temporary-fixture cleanup. Route read-only DxUi source identity and post-checkout Git queries through contained no-window capture with separate streams, literal arguments, actual exits and no artifact-write delegation. Preserve immutable build-receipt bytes when identical artifact identity is republished with a new build interval, while validating full candidate metadata and rejecting governing-identity or canonical-record mismatches. Validate captured-Git fixture module ownership under strict Pester scope. Capture the local consumer compiler-host and fixture VSwhere/MSBuild metadata probes through the same silent no-window boundary, retaining separate streams and exact exit checks. Capture standalone restore, root build and vcpkg VSwhere metadata through one shared no-window stream projection, preserving selection and interactive build/installer behavior while retaining actual query exits and independent native-query controls; historical foreground attribution and product qualification remain unproved. Add a fixed same-binary Local ancestry marker-proof component protocol to the ordinary FileOps runner, retaining identity-less treatment evidence, per-call costs and untimed real Copy witnesses; actual paired/native/Full evidence remains pending. Adopt qualified API4 dependency source 7fb2ab71852087d93b3a3e5b3ba504c37f56267c with matching lock/test expectation and canonical Source consumption; final consumer build, ABI, native and Full acceptance remain pending. Capture remaining background Git planning, inventory, graph, provenance and vcpkg bootstrap processes without changing raw/line/stdin identity semantics, delegated provisioning authority or interactive payloads; preserve source-specific evidence and pending consumer qualification. Decode known Git stdout as UTF-8 through explicit per-child policy while preserving non-Git defaults, stderr, ordered stdin, raw readers and global console state; cover actual Unicode paths under CP437 and UTF-8. Keep selected native test fixtures behind explicit captured argument-vector execution, preserve asynchronous versioning ownership with hidden launches, and validate real installer batches through a private no-window fixture seam without changing production installer inheritance. Capture engine-free formatter and Ghostty metadata while preserving formatter admission, pin checks, arguments and failure outcomes. Retain bounded failure-only Git staging diagnostics in archive transport tests, preserving original assertions and failed qualification evidence; fresh validation remains pending. Retain bounded hosted setup exception traversal/emitted text, omit recursive aggregate summaries, and retain captured native error codes without changing foreground admission, cleanup or original failure authority; the historical ARM boundary cause remains unproved. Bound archive transport fixture housing below Git legacy full-path limits while preserving its 800-file, large-stderr, Unicode and ordered-hashing workload and original failures. Preserve the original hosted focus-query error with failure-only bounded context and reject stale inline native implementations without relaxing admission or restoration. Extend the read-only hosted DesktopProbe with bounded foreground identity/class and explicit-thread versus foreground-zero GUI evidence, retaining actual architecture, non-atomic uncertainty and no acceptance authority; existing focus acquisition and restoration remain unchanged.
- Preserve viewer-harness unhandled fault evidence through COM teardown in the marked run, with an actual
  contained crash control verifying the original exception, dump and sidecar. Passing diagnostics do not
  supersede the earlier unexplained viewer access violation.
- Preserve generated version-header timestamps when their content is unchanged so ordinary warm builds avoid unnecessary recompilation; changed version numbers and module metadata still invalidate consumers through the normal MSBuild dependencies.
- Keep qualified SDK compilation compatible with absent Visual Studio support-library defaults while preserving core library paths, exact dependency bytes, and current local/main gates. SDK mismatch diagnostics now identify the required and next actual path.
- Updated the shared SDK library-path guard to admit only freshly absent optional ATL/NETFX default directories after normalization, retaining required compiler/Windows/CRT paths and the existing main native and production gates.
- Preserved the historical six-profile Source build record with its exact source, engine and receipt identities; it grants no acceptance to newer source or pending runtime qualification.
- Attribute popup idle-cadence task snapshots to bounded test-only source-line counters so excess work retains an actionable caller breakdown. Keep production state/signatures and all timing, snapshot and heartbeat assertions unchanged; this instrumentation alone does not claim a cadence repair.
- Use the canonical process-owned desktop observer in overwrite-preservation coverage so unrelated foreground changes remain diagnostic while transient owned activation, missing observations and event-drain failures still fail; keep all exact byte, hash, file-ID and closed-inventory assertions.
- Preserve normal full/single-project build receipts when the optional project union is empty or null, restore the local SDK command's tooling navigation entry, and check artifact admission at the actual native writer boundary after independent sandbox planning.
- Add an explicit local Release SDK application build in fresh leased outputs, including plugin and language-resource intermediates. Keep ordinary dependencies under the existing platform lock, refuse abandoned or contaminated inputs, and retain actual ABI and linker-input verification. Local build results grant no test, repository or production qualification.
- Isolate the identity-less Delete fixtures' bounded diagnostic budget so preceding actionable rows cannot evict their technical logging witnesses. Restore the original setting and remove only owned task diagnostics; production retention and existing outcome assertions remain unchanged.
- Exercise the shared generated qualification matrix, initialize the deep Git fixture with long-path support, and keep each R0e classification attempt separate. Recognize the exact GitHub compute-agent console as an observation-only hosted surface; never close it or waive foreground, focus or restoration checks. Preserve the original failed native runs; these tooling repairs do not qualify unresolved File Operations or viewer failures.
- Build the native test surface for every test-runner mode, including focused Release, and reject a production receipt or executable without its ENABLE_TESTS resource before in-product selftests can wait for desktop admission or launch. Use the canonical positive-block assertion to prove enabled-image admission; production packaging remains test-disabled.
- Acquire retained-run security descriptors directly from the safely enumerated file objects, avoiding repeated PowerShell provider setup while preserving exact ACLs, file/stream hashes, metadata, link refusal and archive verification.
- Avoid repeatedly scanning historical runs whose unsafe links already prevented archival. Automatic startup preserves those runs through recorded refusals and reports a count; explicit archival still verifies the full current tree after repair. Existing owner/path checks, failed evidence, transient retries and current-run archive verification remain required.
- Let explicit exact local Full Resume retain independently verified successful entries from a closed failed or interrupted campaign. Failed entries, changed inputs and incompatible artifacts still execute; corruption remains fatal, original failures stay recorded, and hosted/main gates remain unchanged.
- Declare viewer and plugin contract test runtime producers so clean selective builds
  include their required fixtures without borrowing earlier full-build output.
  Preserve runtime assertions and centralized dependency staging.
- A copy or move task can now carry, from its start, what it does when a file already exists: Ask (the
  default), Skip, Replace older or Keep both. No window sets it yet; the start surface of plan I18 will.
  - `OperationAdmission::presetCollisionPolicy` reaches the task through
    `Task::SeedPresetCollisionPolicy`, which writes it once on the conflict arbiter before the first
    collision.
  - Skip and Keep both decide every collision of two regular files that could take an Apply-to-all
    answer, a read-only occupant included; Replace older is the existing `Replace all older` grant set
    from the start. Links, folders and type mismatches still ask.
  - New self-test `RunFileOperationPresetCollisionPolicySelfTest` in
    `FileOps_ReviewRemediationContracts`.
- During a parallel copy or move, each file now stays on its own line of the card while it is
  copied: when one file finishes, the files below it no longer move up a line. The numbers in the
  progress, counts and speed rows keep their width as they change.
  - The engine gives each transfer stream a row slot for its lifetime (the lowest free slot) and
    keeps it when the in-flight array is compacted; the popup snapshot carries the slot and the
    card draws each stream in its slot. A finished file's row stays for 300 ms, then the row is
    blank until another file takes it or the card's reservation releases it.
  - The progress, counts and ETA, and throughput rows use tabular figures on the popup's own text
    layouts. The skipped-counting work summary is measured once per text, width and format
    instead of on every paint.
  - New ETW counters `FileOps.Popup.CardHeightChanges`, `FileOps.Popup.ScrollBarToggles` and
    `FileOps.Popup.WindowResizes`, and new self-test `RunFileOperationStreamSlotSelfTest` in
    `FileOps_ReviewRemediationContracts`.
  - Not part of this change: a reserved width for the widest form of each number, the eased
    height change, scroll anchoring, card enter and leave motion, and the budget case
    `FileOps_PopupLayoutStability`.
- A file operation now keeps the computer awake while it runs. While at least one Copy, Move or Delete task is running or stopping, RedSalamander holds one Windows power request so that the computer does not go to sleep on its own, and gives it back when every task has finished, is paused, or is only waiting for your answer.
  - The request is for the system only. The screen can still turn off, and closing the lid or choosing Sleep still puts the computer to sleep. On a computer that uses Modern Standby and runs on battery, Windows may still enter standby; this has not been measured.
  - While one item waits for your answer, other files of the same task may still be transferring, so the request is given back only after the task has reported no progress for two minutes.
  - There is no setting. If Windows refuses the request, the task carries on and one line is written to the debug output.
  - New `FileOperations::PowerRequest`, `KeepAwakeLease` and the pure predicate `TaskNeedsMachineAwake` in `FileOperationsPowerRequest.h` and `.cpp`, one hook function `Task::UpdateKeepAwake` called at admission, leaving the operation, pause and resume, the wait for an answer, cancel and the terminal state, one resource string in five resource files, and a self-test with a fake power API in `FileOps_ReviewRemediationContracts`.
  - Not part of this change: a preference, keeping the display on, blocking Sleep or lid close, and a measurement on a Modern Standby computer.
- A Move from a location that cannot identify files (a share without file IDs) now copies each
  item and removes the source when it is unchanged, instead of refusing the Move.
  - Before the copy opens a file, the Local provider reads its size, dates, attributes and file
    number. After the copy is published, the provider deletes the source by name only while those
    facts are unchanged, comparing them on the handle that deletes it. Nothing more is asked.
  - Otherwise the source is kept and the item reports `Copied; source kept` with the reason: the
    file changed, it is in use, it carries alternate data streams, extended attributes, encryption
    or a cloud placeholder (this route does not copy them), or a replaced destination file may be
    the source itself under another name. This is a Warning, not an error.
  - A source folder is removed only when the Move emptied it. A source whose open fails is still
    refused. Permanent Delete by name and its confirmation are unchanged.
  - New optional provider method `ReadUnidentifiedMetadataFeatures` on
    `IFileSystemExpectedOccupantPublication` (Local provider), four strings in five resource files,
    and new self-test `RunFileOperationIdentityLessSourceMoveSelfTest` (ten cases) in
    `FileOps_ReviewRemediationContracts`.
  - Limit: a change that keeps a file's size, dates and attributes is not noticed.
- A folder moved onto a folder of the same name at a location that cannot identify files (a share
  without file IDs) now merges, as on any other drive, instead of being refused.
  - The folder itself raises no question. Each file that already exists raises its own decision,
    with the choices that location offers. A Copy already merged there.
  - A source folder that still holds a skipped file is kept, and the item ends partly skipped, not
    as an error. A source folder the merge emptied is removed through its exact binding.
  - A folder onto a file of that name raises the type-mismatch decision (Keep both, Skip, Cancel).
    A destination folder that is a link or another reparse point, and a linked folder above it, are
    still refused before anything changes.
  - New self-test `RunFileOperationIdentityLessFolderMergeSelfTest` in
    `FileOps_ReviewRemediationContracts` (Copy merge, Move merge with a skipped child, Move merge
    that empties the source folder, link destination refused).
- A Move collision can now be answered `Delete source`: the existing destination file is kept, nothing is
  copied, and the source goes to the Recycle Bin. It finishes a Move that was run before. The item's result
  is `Already there; source removed`, not a skip, and the task is not Partial for it.
  - Offered only for a Managed Move whose source is on the Local file system, for a regular file that is
    provably another file than the source: by the two objects' identities, or, at a destination that cannot
    identify files, by a sharing probe (hold the destination denying all sharing, open the source by name).
  - Never a permanent delete: a source whose location has no Recycle Bin is kept, the item ends as a skip
    and a Warning says why. Permanent removal after one confirmation (the rest of D-5) is not implemented.
  - Apply to all covers it only for files with the same size and date; a remembered answer is reused only
    for such pairs. It shares its repeat key with `Replace`, so the latest answer given for all wins.
  - It is published under `More...`; on such prompts `Skip all` moves there too, because the menu now
    holds two commands.
  - New action `ConflictAction::DiscardSource` (appended, existing values unchanged), task counter and
    summary count, four strings in five resource files, policy-matrix coverage and a new self-test in
    `FileOps_ReviewRemediationContracts`.
  - Not part of this change: sources on other providers, folders and links, the one-hour class, and the
    same answer for a Move that the Local provider performs as a native rename.
- When a Move answered `Delete source` meets a source folder without a Recycle Bin, the task now asks once
  whether to delete such sources permanently (`Permanently delete`, `Keep source`, `Cancel`) instead of
  always keeping them. The answer covers the rest of the task.
  - The question is the Move's Recycle-refusal consent card: Cancel is the default, no Apply to all, no
    `More...`. One worker asks; the answer is kept on the conflict arbiter (`sourceNoRecycleBinAnswer`).
  - `Permanently delete` binds the source before the question and again with delete access after it,
    requires the same identity, size and last-write time, repeats the distinct-file proof and consumes the
    bound object with `DeleteIfUnchanged`. A changed source, a second name of the destination, a read-only
    source or a refused delete keeps the source as a skipped item with a Warning; an unknown outcome is an
    Error.
  - `Keep source` now records an Information note instead of a Warning, so the user's own choice does not
    count as a problem.
  - Five strings in five resource files; the Local provider's test seam
    `REDSALAMANDER_FILEOPS_RECYCLE_UNAVAILABLE_DIRECTORY`; new self-test
    `RunFileOperationDiscardSourceWithoutRecycleBinSelfTest` in `FileOps_ReviewRemediationContracts`.
  - Not covered: a source whose location cannot identify files (Delete source is not offered there) and
    sources on other providers.
- The Issues pane now shows, for a file that already existed at the destination, the size and date of both
  files and how they compare, in the words the question used.
  - The prompt observation keeps a typed `ConflictObservedComparison` (both items' size and last-write
    time and the engine's comparison) for a collision of two regular files whose facts were read.
  - `BuildConflictObservedTexts` reuses the shared prompt text builder; the detail adds the summary line
    to the Problem and each item's line under its Source and Destination path.
  - Not done: the finished card of a single-item task (B3.3's second half), sizes on provider routes
    (B3.2; the provider issue callback carries no sizes), and facts for items a remembered answer or a
    policy decided.
- A file collision can now be answered with one of two task-wide choices under `More...`: `Skip all
  with the same size and date` and `Replace all older`. They run an interrupted copy or move again
  without a question for every file already there.
  - Each is offered only when the prompt's own pair matches it and the prompt offers Apply to all;
    choosing it answers the current file and every later matching file of the task. `Replace all older`
    replaces only when the incoming file is newer by more than the two-second timestamp tolerance.
  - They cover plain regular-file collisions only: a read-only file, a link, a folder, a type mismatch,
    the one-hour class and unknown facts still ask. They are consulted before the Apply-to-all answers,
    and `Skip all with the same size and date` and a remembered `Delete source` for all replace each
    other (the later one wins).
  - A policy skip is an ordinary user skip (a Move keeps its source) and opens no content; a policy
    replacement takes the route of a single `Replace`. The card's Result line adds `N already there`
    and `N replaced because older`; the task records one Information note per policy.
  - New actions `ConflictAction::SkipSameSizeAndDate` and `ReplaceOlder` (appended, existing values
    unchanged), two task counters, four strings in five resource files, policy-matrix coverage and a
    new self-test in `FileOps_ReviewRemediationContracts`.
  - Not part of this change: choosing a policy before the task starts (D-13), `Skip` and `Keep both`
    as policy values, a task-wide `Delete source` beyond B4, and item-scoped policy receipts for I18.
- Plan I63 is closed and moved to `Specs/Plans/Done/`, with its checkboxes, decisions and limits recorded
  and its Done path admitted by a focused test. The new plan I64 owns what I63 did not finish: collisions
  that no longer stop their task (designed, with five open owner decisions) and the listed residuals. The
  once-per-task note that items were checked by name, size and dates is now a localized resource string.
- Fixes from a review of the File Operations UX work. A copy with several streams could lose its copied-file
  and folder counts for the rest of the task when one stream finished while another was still copying; the
  counts now stay. Cancel on `This location has no Recycle Bin. Delete the source files permanently?` now
  cancels the task at once instead of letting another worker ask again, and Issues shows that question
  instead of `Recycle Bin delete failed.` Before a Move removes a source at a location that cannot identify
  files, the same-file check now verifies that the location really refuses a second open of a held file,
  and refuses links and folders; where it cannot tell, the source is kept. A keep-awake request that
  Windows refused for the first running task is tried again for the next one. Reordering a queued task
  can no longer overwrite the place a task took when it was told to wait for another. The scanning
  summary of a Delete card no longer leaves an empty line when the list has no scrollbar.
- Build an explicit native project union in one solution operation and retain its exact project/runtime receipt scope. Selftest-only routes can verify their selected application receipt; Full/PR/CI and package gates keep full-solution requirements, and partial builds cannot repair full-solution contamination. Controls cover target injection, duplicate names, missing runtime bytes, stale outputs and incompatible receipt selection; native cold-build and timing acceptance remain separate.
- Report monotonic preparation costs for File Operations profile/volume setup, the existing interactive session lease wait and contained native process start. Start/completion console rows expose the phase of a prelaunch delay without changing native assertions, deadlines, ownership or acceptance; native timing evidence and root-cause diagnosis remain separate.
- Select native project unions before compiling governed affected work, bind producer names into plan contracts and reject source changes before narrowed execution. Unknown/shared inputs, artifact writers and incomplete bindings keep the full build; Fresh Full and exact Resume retain their existing gates. Prose/empty changes with no affected entries avoid native work, its profile lease and historical scavenging, run applicable ownership checks, and archive diagnostic plans with NOT_EVALUATED status.
- Bind local build and validation reuse to the actual clean pinned CI engine inputs, retaining historical evidence and the current local and main gates.
- Preserve rejected validation reason codes and skipped case names in runner failure details, route Terminal debug contract labels through the shared stderr reporter, and make the image reservation test wait for explicit harness release rather than a brief timing window. Acceptance, skip and native qualification requirements remain unchanged.
- Reuse optional exact pinned qualified DxUi SDK inputs for Release builds with
  actual compiler and per-translation-unit ABI guards, live reader ownership,
  linker provenance and sealed dependency records. Reopen original SDK inputs
  before artifact reuse and packaging; retain Source fallback and unchanged pins.
  Keep SDK packages on the separate receipt-verified packaging route and reject
  SDK inputs in the existing Source-only portable attestation format.
  Preserve the application's Windows header macro policy while importing SDK
  integration, and retain strict required artifact downloads alongside the exact
  DxUi-only optional library handoff.
  Preserve the verified SDK recipe through artifact-mutating tooling and profile
  re-attestation; block lost, substituted or changed SDK input before native tests.
  Resolve production localization/plugin targets through the full solution-folder graph, preserving required projects and rejecting invalid target metadata before compilation.
  Keep SDK CI builds and test reuse on canonical vcpkg MSBuild paths without injecting a compiler override that the ABI guard must reject.

  Alternate-volume test acquisition now refuses uninitialized drive-root folders;
  the generic opt-in allows use only of an existing, explicitly initialized marked
  sandbox. It no longer creates a new root or ownership marker during discovery.
  Give each factory-created native child a private compiler metadata-service endpoint so one owned operation cannot retire another operation's shared service.
- Staging files created on Windows paths now end in a real extension: `<name>.<32 hex>[_<stream>].rs-tmp`
  for incomplete content (host bridge stage, Local copy, link and directory stages, the writer's
  overwrite stage) and `<name>.<32 hex>.rs-bak` for a name that may hold an original (Local overwrite
  backup, case-only rename hop). The bridge stage name is now built by the shared bounded-name helper,
  so its leaf stays within 255 characters for a long final name. Leftover recognition is simpler: it
  accepts only the names the current build writes (owner decision D-17), so a leftover written by an
  earlier build is an ordinary file, and a name that only ends in `.rs-tmp` or `.rs-bak` stays ordinary.
  Remote, S3 and MTP names are unchanged.
- The File Operations card list moves less during a transfer. A running card now keeps the rows it
  has needed instead of changing height on every frame that needs fewer: stream rows are reserved at
  their high-water mark and released one at a time after two seconds, a two-fact row that wrapped
  stays wrapped until its facts fit with room to spare for two seconds, and the parallel-transfers
  note and the waiting reason keep their row for two seconds after they end.
  - The rate and ETA text change at most twice per second; the graph is unchanged. The row of a
    completed file keeps its bar column, so its path is not re-truncated.
  - The list's scrollbar is decided for the height the window is about to have, so it no longer
    flashes when the window is about to grow to fit the new content, and it still appears at once
    when the window cannot grow enough or when something asks to scroll meanwhile (the wheel, a
    scrollbar message, revealing the focused control). A pending or running automatic resize now uses the 16 ms
    motion cadence, and the rate history advances once per 100 ms interval even on motion ticks.
  - The rules are small state machines in `RedSalamander/FileOperationsLayoutStability.h` with
    compile-time contract checks. The popup's debug layout snapshot reports the reserved stream rows
    and the scrollbar decision.
  - Not executed: the popup self-tests need the desktop. Cases that scroll or compare card heights
    right after a change may need a settle step; they are listed in the plan's implementation log.
  - Not part of this change: tabular figures, stable stream slots in the engine, an eased height
    change, scroll anchoring, card enter and leave motion, and the sequence capture.
- Queued file operations now start in the order of their cards. A task takes its queue place when it is
  admitted and keeps it while Preparing, so a later task that prepared faster no longer starts first. A
  task is passed only while it waits for the user's answer on its own card or is queued behind a named
  task, and it starts next once that reason clears; a task that is cancelled or fails before starting
  gives its place up at once. Active cards are ordered by one key, so a card no longer moves when its
  task starts. A waiting card states its place (`Next in the queue`, `Position N in the queue`), and Move
  Up or Move Down is offered only for a move the engine performs, never across a task queued behind a
  named task. Seven engine scenarios of the start order run inside `FileOps_IdentityInterlockWaiting`
  and pass; the popup cases (position text, move edges, card order) wait for an agreed desktop time.
- A plain click in the pane that is not active now makes that pane active and moves the cursor to the
  clicked item without changing that pane's selection; a click on the empty area changes nothing. Ctrl,
  Shift, right-click and double-click keep their meaning, a middle click only activates the pane, and a
  drag from an item outside the kept selection drags that item alone. The second plain click selects as
  before. Removed the main window's parent-notify handler, which compared a value Windows leaves
  undefined for mouse buttons and never matched. Three Commands cases
  (`cmd_pane_folderView_activation_press_*`) cover it; they are written and compile, and their execution
  waits for an agreed desktop time because the Commands suite takes keyboard and mouse focus.
- A menu button in the File Operations popup and in the pane decision mirror is now shown only when its
  menu holds at least two commands. `Skip all` is a direct button before Cancel on a collision or retry
  prompt, and a finished task with a single command shows it as its own button. A finished task with
  no command no longer shows a `More...` button that opened an empty menu. The button and its menu
  are built from one list. Recycle escalation's `Delete all remaining permanently` and `Delete all
  remaining by name` were each alone under `More...`; each is now a direct button before Cancel, never
  the default and never the Escape action. The policy self-test, the popup cases and the visual
  gallery are updated and a test hook counts flyouts opened with fewer than two commands.
- A Move of a file onto an existing file on a share that cannot identify files no longer fails with
  `Errors: 2` and no choice. The task now asks, before any byte is copied, with the size and date of
  both files: Replace, Keep both, Skip, Skip all or Cancel. Keep both publishes beside the existing
  file and completes the Move; Skip keeps both files.
  - Replace on such a share uses a new optional provider contract,
    `IFileSystemExpectedOccupantPublication`, implemented by the Local provider: the new file is
    copied to a stage, and one replacing rename publishes it only while the existing file still has
    the size, dates and attributes read before the decision. A changed file replaces nothing and the
    decision is asked again; a refused rename (file in use) leaves both files and removes the stage.
    No handle is held on the existing file during the copy and no backup copy of it is made. The task
    notes once that replaced items were checked by name, size and dates.
  - A route that cannot qualify (a folder source, a destination that cannot prove what it published)
    keeps the earlier refusal.
  - `FileOps_ReviewRemediationContracts` covers Skip, Keep both, Cancel, Replace, Replace read-only, a
    file changed after the decision and a file in use at the rename, each for a share-wide and a
    single-file identity gap.
- One failed item no longer reads `Errors: 2`. The counters on a task card count problems: the
  trailing `task.result` Error is not counted when an Error of the same task already explains the
  failure. The record is still written to Issues, the log and the export, and it counts when it is
  the only Error. The two visual-gallery fixtures of the failed Move card use `Errors: 1`.
- A name-collision question now says how the two files compare. Each file's line shows its size and
  date followed by `Newer`/`Older`/`Same date` and `Larger`/`Smaller`/`Same size`; when both are the
  same, one line says `Same size and date`, and `One hour apart, same size` covers the
  daylight-saving shift of FAT volumes and some servers. Dates within two seconds are the same.
  - The engine computes the comparison once (`FileOperations::CompareConflictItems`) and publishes it
    with the decision. The task card and the question over the pane share the text
    (`BuildConflictPromptItemText`); the question over the pane now also shows each file's size and
    date, which it did not before.
  - Eight new strings in the base and the four satellite resources.
  - Not part of this change: the exact byte count in a tooltip, the size of items on provider routes
    that report none today, and the same facts on the Issues row of a skipped or failed item.
- Plan I62 explicit state-machine and lifetime-safety remediation across RedSalamander, RedSalamanderSearchService, RedConfigure, Common, bundled plugins, and PowerShell tooling (`Specs/Plans/WIP/ExplicitStateMachines_2026-11-10.md`).
  Static specification, tooling-inventory, and changelog gates pass; native slice implementation and qualification remain pending.
- Repair hosted validation fixtures without weakening their assertions: exercise the actual manual architecture selector, enable Git long-path support for the deliberately long compiler-host fixture, and isolate repeated partial-command runs. Hosted desktop retirement logs now preserve the inner exception cause while retaining failure. Native x64/ARM64 acceptance remains required.
- Record the I61 cross-repository testing and integration acceleration option catalog (`Specs/Plans/WIP/TestingAndIntegrationAcceleration_2026-11-09.md`) and index it in `Specs/Plans/WIP/README.md` for owner review across `RedSalamander`, `DxUi`, `RedPrism`, `RedTilde`, and `RedXe`.
  Validation: `Get-SpecInventory.ps1 -FailOnFindings` and `Test-Changelog.ps1` pass; no normative contract or runtime behavior is changed until selected options are approved.
- Adopt explicit owned-prose exclusions and the shared CI guard so new runtime Markdown and notice files retain native qualification; preserve existing native gates and historical artifact identity.
- Rewrite and relocate I61's organization-wide testing and integration acceleration handoff to the shared .github project's Specs/Plans/WIP, replacing the product-owned copy with an ownership link and adding the WIP-to-Done completion rule and indexes there; implementation and native qualification remain pending.
- Reuse bounded immutable impact-pattern matchers during planning while reevaluating every path; preserve wildcard, literal, Unicode and invariant case behavior across cache hits and eviction.
- Retry transient Ghostty/Zig archive download failures within explicit connection, transfer and process bounds while preserving every locked hash and offline check.
- Bind hosted regression to its canonical runner's create-only exact summary reference, verifying run/profile/gate and final bytes instead of discovering summaries by archive location and timestamps; keep positive execution and Release failure detection required.
- Adopt the shared engine's ABI-indexed vcpkg fallback cache and manual native dependency caching; keep compiler-free PRs, exact dependency pins and every native qualification gate.
- Keep direct changelog Markdown from selecting native builds/tests during affected iteration while validating fragments before every execution; unknown or executable Changes inputs still select conservative coverage.
- Allow the selected hosted native x64 interactive fixture to use the existing guarded owned-window keyboard handoff when direct foreground acquisition is refused.
- Fix hosted test focus restoration after modal viewers close by making the owned return window eligible for automatic activation.
- Keep focused file-operation actions visible when the viewport changes during keyboard traversal, while preserving explicit scrolling.
  The controlled resize and manual-scroll checks passed in three focused repetitions; hosted x64 Full and NAS qualification remain pending.
- Synchronize the File Operations apply-to-all test with a real waiting worker before measuring conflict convergence.
- Make the isolated Terminal localization fixture observe copied-module unmapping within its existing unload budget and report scratch cleanup errors.
- Synchronize same-destination overlap coverage at the prepared-copy boundary, and verify canceled copies publish no destination members.
- Add the I60 pre-production readiness and bounded simplification execution plan (`Waves 0-5`),
  documenting plain-language root causes, WIL/RAII-compliant fixes, test gates, and post-cut
  deferrals across `main`, `PR #200`, `PR #201`, and `origin/ci-state`. Runtime code and build
  outputs remain unchanged; native qualification belongs to the implementation waves.
- Track process-owned foreground activation during popup recovery while preserving unrelated desktop activity.
- Require successful Pane Filter accessibility value reads and retain diagnostic identity after capturing the original value.
- Record bounded pane-filter prompt snapshot, accessibility value-read and foreground evidence when the focused UI Automation comparison fails.
- Isolate the NavigationView suggestion keyboard fixture from observed pointer hover while retaining its focus, selection and stale-result assertions.
- Preserve each native self-test's original process exit before result normalization and archival, so missing results and archive failures retain the exit needed for diagnosis; retries receive separate records and failed writes stop validation.
- Allow the configured NAS identity-less scale correctness case one scaled three-minute post-consent deadline while retaining its safety and full-deletion checks.
- Arm fake MTP delayed-reader watchdogs after reader setup so the short timeout targets the intended read.
- Propose the libghostty-vt 1.0 migration for review, with a complete public ABI/API inventory,
  private patch rationale, ordered implementation and qualification gates, rollback, and separate
  terminal experience opportunities. The dependency and runtime remain unchanged; native acceptance
  belongs to the future implementation.
- Record the 12 locked-in owner design decisions (`D-01`–`D-12`) and codebase contract refinements in
  the active `I60` pre-production readiness plan (`Waves 0-5`), covering in-cut `PR #201` gating,
  unsigned byte-promoting publication, `Symbols.zip` and declarative Winget metadata, 15-plugin
  `--package-smoke`, strict preview-first Batch Rename `Enter`, unconditional Search Service
  reparse-directory skips, 4-satellite translation completion, pause-only transfer-slot yield, and
  16-worker NAS scale-delete RPC reduction preserving `FILE_SHARE_READ`. Runtime code and build
  outputs remain unchanged.
- Allow the explicitly approved hosted ARM64 WSL update startup console to retire after strict process and argument verification.
- Run hosted interactive UI checks on the rendered Default desktop across active qualification callers, with an owned foreground window and verified restoration of the original foreground and native focus. Preserve raw native exits in retained hosted artifacts. Alternate-desktop capture failures are retained; platform capture and input qualification remain required.
- Preserve the hosted foreground worker's inherited Default desktop access while verifying its desktop context before admission.
- Allow a transient null foreground during the bounded hosted test desktop return while retaining ownership and focus verification.
- Require a real neutral foreground and focus window before hosted interactive tests start, keeping its message queue alive for restoration observers and joining its owning thread before desktop handles retire. Preserve setup failures, input and screenshot assertions, child containment and verified restoration.
- Keep the hosted UI desktop lease until its owned window thread has stopped, including slow retirement failures, so cleanup cannot change focus after another interactive test starts.
- Keep the hosted test boundary eligible for automatic foreground return after verified acquisition and service its message queue during bounded restoration.
- Prepare eligible hosted ARM64 interactive test entries with the specifically approved stock account and Search surface checks, retaining guarded close evidence while preserving native focus, input and capture assertions.
- Admit the hosted ARM64 test fixture through a bounded owned hotkey handoff when Windows refuses direct foreground activation, preserving key-release, focus, restoration and native suite checks.
- Settle the private Find Files queue probe's window-creation notifications before injecting ordering witnesses, and independently verify that a DWM notification blocks result draining. Preserve the exact queue-head and child-input assertions.
- Retire the recursive-copy matrix's owned source and copied junctions with sandbox-checked no-follow cleanup, while checking that source, copied, and target canary bytes remain unchanged.
- Preserve bounded diagnostics for Commands dialog and editor marker failures without changing test assertions or waits.
- Settle queued Batch Rename preview and target rebuilds in waiting test snapshots, with a regression that verifies pending work is completed before mode controls are asserted.
- Use a fixed invented root name in the ViewerSpace capture fixture so breadcrumb pixels do not depend on machine uptime; preserve the existing visual assertions.
- Report ViewerSpace capture failures with the original pixel witnesses, child geometry, DPI, monitor bounds, and navigation host state to help diagnose hosted composition failures; validation remains pending.
- Record bounded foreground admission diagnostics when the ViewerSpace keyboard test cannot activate its owned window.
- Retire source-scanner fixture junctions and file links in finally blocks, preserving their target bytes. Successful scanner checks now leave relocatable run evidence rather than failing the final archive on an absolute link.
- Keep Local root probes limited to attribute and synchronization access so a directory oplock cannot force the UI to wait for a lock acknowledgment. Exercise the actual provider helper against an owned read-handle oplock and preserve exact fixture bytes.
- Pilot the existing native foreground hotkey check on a temporary desktop owned by the hosted test entry, preserving the warning, assertions, contained child drain and original desktop restoration. Bind the fixture to validation fingerprints; creation or restoration failures remain failures and the filtered pilot does not qualify Full coverage.
- Avoid re-encoding Local route tokens after a fresh matching volume identity hits the existing cache.
- Correct the inline rename refusal selftest and specification to preserve the existing pre-mutation `NotAttempted` result, with an independent source-byte witness and detailed failure diagnostics. Native validation remains pending.
- Use the verified owned input-desktop fixture for this project's hosted native interactive entries, retaining real keyboard/focus assertions, the existing warning, contained process drain and verified restoration. Local/self-hosted runs and matched historical comparisons keep their original desktop; inherited requests are cleared unless selected by the current role.
- Add explicit hosted ViewerSpace capture and paired Release R0e diagnostics with immutable source, profile and raw-evidence checks; retain failed baselines without promoting Full coverage.
- Add an explicit read-only hosted desktop diagnostic to investigate foreground refusal on the existing native runners. Preserve individual access errors, source identity and pending interactive qualification without changing input, activation, display settings or test requirements.
- Resolve canonical existing Local paths with fresh, metadata-only no-reparse handles and a matching current volume-GUID observation. Links, missing/noncanonical paths, SUBST, remote or unknown mappings and any uncertain result retain the existing Win32 resolver. Preserve fresh route classification, cache identity/expiry and the original timing workload and deadline; record independent root-proof counters for validation. Reuse one Windows device-name policy with ordinal case comparison, keeping reserved-name detection independent of the process C locale.
- Record focused File Operations popup geometry and accessibility witnesses when conflict traversal or task disclosure assertions fail.
- Retain precise conflict-inspection and popup idle-cadence witness failures in native test results so hosted failures can be investigated without their separate trace.
- Preserve capability/admission counts and timing components and failed safety sub-witness names in File Operations case failure results so hosted qualification failures can be diagnosed without a missing trace; retain the existing workload, performance ceilings and safety assertions.
- Run the same-name file/folder inspection checks inside a current enumeration settlement. A displayed folder can retain its rows during a refresh; the test now waits for the correct generation before injecting its synthetic twin, preserving every ambiguity and selection assertion.
- Verify grandfathered TestRuns relocations against the ancestral public snapshot when the original implicit baseline is unavailable, preserving exact manifest identities and fail-closed custom baselines.
- Add two explicit hosted diagnostic scopes with exact case and evidence checks while retaining Full as the manual native-suite default.
- Record separate owned foreground-handoff attempt and thread-state diagnostics when interactive self-test admission fails, preserving the existing focus requirements.
- Preserve provider separator rules when recognizing extended drive roots during parent traversal.
- Preserve filesystem root separators and stop parent traversal at absolute drive and volume-GUID roots without treating volume devices as directories.
- Record bounded, failure-only admission diagnostics for the independent-volume File Operations fixture, including the time spent capturing its scalar witness.
- Permit one guarded foreground request after a refused dispatched hotkey and complete key release, retaining strict hotkey-only admission and independent handoff diagnostics.
- Record the owned-window guard, foreground request and desktop-session facts when a Commands test cannot acquire its required foreground window.
- Resolve relative CI engine checkout paths from the current PowerShell filesystem location.
- Correct the ViewerSpace keyboard fixture to verify that Escape clears the filter, hides analysis, and then closes the viewer from the focused map.
- Keep historical-review banner provenance visible by excluding Markdown link, image, math and escape constructs from the bounded banner body.
- Require historical-review banner provenance to appear outside hidden Markdown reference definitions.
- Fix repository source audits incorrectly excluding every finding when a checkout is located beneath a directory named `.build`.
- Preserve the approved alternate-volume test-sandbox root and ownership marker during run cleanup, including when retained evidence keeps the root nonempty. Add a post-cleanup marker guard.
- Close singular Local file-operation discovery on early failures while preserving early finality and preventing whole-tree replay after closure.
  Classify the exact Local discovery API fixture as a no-activation, non-desktop witness.
- Use the Full suite's bounded build parallelism for its targeted plugin deployment fixture, retaining the timeout, output restaging and receipt checks.
- Set a finite 60-minute guard for the Full tooling deployment fixture's targeted compiler operation, retaining its rebuild, restaging, and receipt checks.
- Observe owned activation throughout the File Operations waiting-card capture without treating a switch between other applications as a fixture failure.
- Prevent a failed bridge transfer with unknown or already published output, or retained stage debt, from replaying the primary operation. Preserve source retention for copy-only Move failures, and distinguish intentional Skips and successful unverified copies from independently failed work.
- Make the live folder discovery capture deterministic by holding the selected traversal at a real open listing report until capture finishes, with cancellation-aware bounded cleanup.
- Clean up all owned synthetic completion records after the File Operations issue-text fixture so later safety checks start with an empty task history.
- Keep a handled new-file commit collision out of the File Operations error count when Skip preserves the appeared occupant. Other commit failures retain their diagnostics.
- Recheck appeared destination occupants through bounded, authority-guarded bridge admission, keep retry progress distinct from retransmitted bandwidth, and isolate fake-device collision checks from earlier recovery state.
- Update the shared per-item scheduler fixture to verify exclusive task admission, the subsequent task handoff, and concurrency within each task under the current transfer policy.
- Preserve root and descendant Skip results when a bridge transfer encounters a directory-versus-file conflict, while keeping sibling failures visible.
- Preserve concurrent progress across roots of one File Operations task while keeping their combined file transfers within the shared limit. Cooperative Local Copy participates in the task budget; opaque providers retain exclusive fallback, cancellation and identity guards.
- Keep the deferred-consent matrix item-scoped so each expected prompt is independently exercised and checked.
- Correct popup accessibility, conflict, restart, export-fault, and ViewerSpace cache fixtures while retaining real input and content assertions; report task state when the admission benchmark cannot reach its existing gate, and verify terminal failure after partial directory publication.
- Avoid requiring attribute-write access to delete a corroborated nonreadonly child by name.
- Preserve descendant Skip outcomes when a reparse-tagged selected root binds as a directory and is traversed.
- Pass the receipt's frozen build number to artifact-writing deployment checks and verify their resulting receipts.
- Establish visible decision controls and fresh UIA providers before validating synchronous two-task conflict focus, preserving exact keyboard bindings and proving no render repairs the asserted transaction.
- Add a shared parallel-transfer limit (default four, configurable from one to sixteen in Preferences > File Operations). Distinct new regular-file destinations can transfer together when NAS directory IDs are unavailable; conflicting names, overwrites and folder work remain serialized. Moves retain their sources when publication cannot be proved. Waiting cards explain capacity and safety waits. Add settings, real Preferences interaction, scheduler, copy/move, cancellation and localized presentation coverage.
- Correct review regression fixtures to consume and clear transaction faults, respect exclusive transfer admission, measure actual offscreen keyboard targets, isolate Find queue ordering, and verify ViewerSpace cold-window and same-window cache lifecycles with the existing performance limits.
- Keep the original July audit campaign provenance checks exact while requiring later historical reviews to identify their own reviewed commit, date and live work index; reject missing or misplaced provenance.
- Require review provenance warnings to be rendered opening alerts, rejecting fenced examples, later quotations, and provenance in comment-shaped spans and unsupported raw HTML while preserving dated legacy and newer-review provenance checks.
- Archive source-bound Release evidence for queue admission, identity waiting, Permanent Delete and pin-handoff contracts, together with the failed configured NAS scale run. Curated metric rows retain their original bytes and ordered raw-input digest bindings. The NAS deadline and human review remain open; this evidence does not establish Full or native ARM64 qualification.
- Preserve explicit microsecond units for zero-duration performance records and transfer-wait metrics, and reject mixed-unit analyzer summaries and comparisons; retain exact counter and auxiliary-field semantics.
- Distinguish an unavailable NAS scale-test completion from a successful provider result and record synchronized task/admission state at the existing wait deadline before cancellation.
- Restore the pinned-tree Delete scale fixture through the canonical configuration path, verify normalized provider settings and the effective budget, and preserve the caller's exact host configuration and dirty state. Local witnesses cover defaults, nondefault settings and early exits. Bounded disposition substage diagnostics distinguish extended and legacy calls, handle close, read-only handling and completion callbacks while retaining the existing workload, deadlines and identity checks; NAS acceptance remains open after the configured scale case missed its existing wait.
- Make the identity-less Delete scale fixture use and restore an explicit Local provider concurrency, and record bounded per-walk diagnostics for its deletion stages.
- Classify the Find queue-order probe's hidden message-only STATIC parent precisely and retain negative audit coverage for visible native controls.
- Align overlapping Copy test actions with serialized admission, explicitly recurse the live-output directory fixture and fail unexpected publisher prompts early. Preserve no-activation path-detail coverage by checking initial focus before UIA Invoke and separately observing virtualized cards and retained actions clipped outside the viewport.
- Restore eligible queue-order controls on tasks waiting for transfer capacity or identity while keeping unsafe Start now actions unavailable.
- Let nonactivating waiting-card captures tolerate unrelated desktop activity while continuing to reject activation of process-owned windows.
- Keep directory Delete cards in Preparing while acquiring their checked authority and finishing consent, with Waiting for decision taking precedence while the question is open.
- Remove every fixture-owned synthetic completion after File Operations producer tests so later idle-state checks do not inherit their results.
- Preserve the running transfer limit when private workspaces attach settings, observe conflicting admissions atomically during handoff tests, and reserve admission for eligible older exclusive transfers so later jobs cannot starve them. Integrate the retained Shift/late-paint fixture repairs and current main; focused validation and remaining platform qualifications are recorded with the review evidence.
- Integrate the shared transfer limit with per-field Preferences merging and task-owned cancellation, preserving concurrent popup settings. Keep live-output warning coverage on a publisher with released file handles and separately verify that a retained bridge publication authority makes Delete fail safely without changing either file; preserve the original failed run alongside follow-up evidence.
- Let queued Local directory deletes retain a nonblocking identity witness until predecessors finish, then verify and pin the same directory for confirmation and deletion. Serialize overlapping host work, preserve deferred consent after readiness, and release strict leases before admitting successors.
  - Retire each old directory metadata pin through a checked optional handoff so retained identity snapshots do not keep the task's own deleted directory pending; reject active readers and unavailable or mismatched authority before mutation.
- Keep denied Delete opens out of the by-name fallback even when an earlier metadata probe cannot report an object identity.
- Update File Operations source-contract coverage for deferred directory Delete authority and preserve exact-object and confirmation checks.
- Wait for an observed hosted frame and exact visible Cancel control when preparing the two-pending-conflict UI witness. Record focus, scroll and geometry through setup while retaining the existing bounded wait, full-visibility predicate and subsequent synchronous no-frame binding checks. A persistent focus-reveal failure remains a failed test.
- Repair the short File Operations keyboard fixture by delivering and verifying balanced retained-host Shift messages, and replace the late-paint control's fixed sleep with observable timer readiness inside its original deadline. Preserve failed initial receipts and independent counterfactual controls; full native regression and publication gates remain required.
- Report synchronized task, preparation and admission witnesses when the File Operations preconsumption gate fails, retaining the 60-second deadline and rejecting a task that terminates before entering the gate.
- Keep blocked file operations in Waiting after Start now, and explain when a location's unavailable file identifiers force operations to run one at a time. Hide Start now for that safety wait and suppress Counting and zero-byte transfer activity until admission. Add deterministic admission/cancel and English/French waiting-card regression coverage.
- Track the public unified-CI native and artifact-only Prepare acceptance with original source-bound receipts, retain the exact scope and timing of obsolete-run cancellation approvals, and keep private-project readiness and broader runtime qualification with their existing owners. DxUi retains internal SDK artifacts without a publication workflow.
- Consolidate the remaining advisor-survey documentation and routing work into one indexed WIP plan, preserve all six superseded survey files as retired Done records with source provenance, remove the old root queue, and update current references with exact archive-admission guards. Product implementation and qualification remain with their existing owners.
  Validation preserved all six original body hashes and unchanged existing Done history; specification and tooling inventories passed. Focused checks recorded 148 passed, one pre-existing historical-review provenance failure and zero skips; the new archive-admission control passed. I58 records the failure and its bounded follow-up without claiming Full or product qualification.
- Record a historical review of the WIP folder at `eb779e0bd836`. It checks plan accuracy against the tree, remaining source work, a recommended ship order, and folder-quality defects. The record authorizes no implementation and does not change the live index.
  The review is `Specs/Reviews/WIP_FolderQuality_2026-11-01.md`, routed from `Specs/Reviews/README.md`.
  Validation is a static citation pass of that commit. No native build or Full ran. `Tools/Test-Changelog.ps1` did not run in this environment because PowerShell 7 is absent.
- Make the SearchService contention fixture acquire its owned pipe across listener
  recreation within the existing deadline, retain operation timing assertions, and
  add a deterministic bounded missing-listener control.
- Preserve parallel search cancellation and callback failures when the last result
  arrives after workers finish; cover that ordering with a deterministic fixture
  gate and keep normal successful completion unchanged.
- Update the I36/I50 review plans with passing noninteractive Release, portable ZIP and stock-checkout evidence; retain native ARM64, physical-device, foreground and environment-specific acceptance as pending while preparing the remediation for review.
  Register the preserved stock-checkout recipe as an explicit consumer of the canonical validation-fingerprint module.
  Preserve current-main CI/test contracts during integration and reuse the canonical SearchService fixture connector with real open-attempt observations.
  Keep the incoming expanded I50 findings, including the separate Delete stream-context race, explicitly open instead of extending older validation claims to them.
  Repair live references to the exact relocated evidence targets without modifying protected historical payloads.
- Harden file operations and viewer lifetimes after revalidating the October merge reviews.
  - Preserve exact Local publication/abort authority, long filenames, link targets and Hidden attributes;
    use direct non-atomic MTP creation with truthful partial-publication and Move-source outcomes.
  - Fix worker host-service dispatch, cancellation wakeups, directory-cache cancellation, interrupted-Move
    notice ownership, conservative leftover cleanup and concurrent Preferences changes.
  - Preserve Windows ordinal path identity for supplementary-character filenames in cached overlap
    checks and required rename keys.
  - Dispose ViewerSpace's private cache at Close, retain visible unreadable-subtree markers, and improve
    viewer navigation, loading, localized counts, popup minimization, path-detail feedback and Issues export.
  - Pin formatter behavior, exclude build/test sidecars from installers, preserve historical evidence while
    shortening checkout paths, and strengthen scoped test verdicts and failure diagnostics.
  - Check offline dependency constraints against immutable pinned registry data while preserving existing
    managed checkouts and keeping live tool/bootstrap acceptance separate.
- Remove MSI and MSIX packaging from the RedSalamander solution, build command,
  release automation and active documentation. Keep portable ZIP and winget
  delivery with receipt validation and clean-extraction smoke checks; reject
  ProductionOnly plus ZIP because that build omits the matching smoke-test host.
- Fix test-disabled leftover cleanup builds by guarding the test-only scan completion target with
  `ENABLE_TESTS`. Native build and runtime validation remain pending user testing.
- Preserve legacy interrupted-Move notices across the breadcrumb format upgrade, withholding them while another instance may still be their writer, and synchronize notice IDs with queue-key allocation.
- Bind portable-package receipts to the final native binaries and their DxUi
  provenance, reject mixed test-surface metadata, and refuse native output changes
  during staging before receipt publication.
- Use the owned warned Alt+F24 shortcut for native test foreground admission, preserve partial input/release cleanup and the 500 ms bound, and report the actual foreground-request result. Make the independent-volume control explicitly own and restore Parallel admission without relaxing overlap, byte or performance checks. Preserve the additional ARM64 failures and keep native qualification and Prepare acceptance open.
- Align the short File Operations and decision-mirror keyboard regressions with the specified More-first, Cancel-last order and modeless close affordance, retaining visible focus, safe defaults, Escape and decision-ownership assertions. Reconcile the self-test guide with compiler-free PR checks and manual extended qualification. Record the owner's single obsolete-run cancellation and nine admission-only skips; public native qualification and artifact-only publication acceptance remain explicit in I56.
- Archive standalone harness evidence before disposable-run cleanup, record the fresh native fixture rerun and merged RedSalamander repairs, and keep hosted Release/Prepare acceptance open until actual successful receipts exist.
- Harden the raw SearchService test connector against listener replacement and bound observation of asynchronous viewer foreground restoration without relaxing desktop ownership; retain exact File Operations failure diagnostics and record completed DxUi native SDK qualification. RedSalamander's full native qualification and artifact-only Prepare remain required.
- Record verified x64/ARM64 native qualification and artifact-only Prepare acceptance for RedMonitor and RedXe, public engine/security/metadata deployment, and unchanged private sources in I56. Keep the remaining DxUi SDK and RedSalamander gates explicitly pending.
- Repair stale CI contract checks for the shared compiler-free PR gate, manual qualification, canonical dependency restore and owned winget installation receipts. Preserve ARM64 foreground-admission diagnostics in case failures; native qualification and artifact-only publication preparation remain explicit I56 gates.
- Record the successful trusted-main read-only check of the shared winget credential, verified public repository access excluding DxUi, and removal of repository overrides. Keep native, private repository and actual publication acceptance open in I56.
- Replace the completed credential-promotion action with an explicit read-only authentication and scope check at its existing path. Keep organization secret access and repository overrides visible in hosted acceptance; native qualification and publication remain separate gates.
- Adopt shared CI v1.0.6: DxUi SDK ZIPs stay internal with no publication workflow; application publication remains manual and artifact-only. Document the organization token route and separate implementation closeout from source-bound hosted acceptance; no product or winget publication is performed.
- Record merged CI implementation closeout, removal of DxUi hosted publication and the executed token-promotion permission refusal. Keep native qualification, private hosting and organization-credential readiness explicitly open in I56; no product was published.
- Extended the I50 review of `main` to `8f0563355` (PRs #146-#155) and re-checked every earlier finding.
  The revision fixes H2, M29, M33 and M34 and records six partial fixes. It adds two High findings: a
  Local Delete per-stream context that two workers share on machines with 16 or more CPUs, and hosted
  ARM64 Commands failing every case at the foreground handoff. It also adds ten Medium and seventeen Low
  findings, seven simplifications, the scheduled-run diagnosis and owner questions Q15-Q22. No product
  code changed; `main` remains not production-ready.
- Confirm emergency overrides apply to PR merge checks only, and record successful two-architecture RedXe/RedMonitor v1.0.5 qualification and prepare-only promotion plus DxUi v1.0.4 SDK proof; retain remaining all-project acceptance gates in the active CI plan.
- Record the v1.0.5 rollout to four public projects, matching private candidates, verified emergency PR settings, real native barrier/ZIP/Prepare evidence and stale-engine publication refusal; retain pending hosted, visibility and publication acceptance in the active plan.
- Pin the common CI engine to v1.0.5: verify native portable winget registration, every installed command alias, declared smoke probes and owned cleanup; retain the compiler-free custom dependency status observer and recorded owner-only emergency PR merge route. Publication remains an explicit action requiring both matching native Release regression and production ZIP receipts.
- Document the explicit organization-owner, PR-only emergency merge route with a recorded reason and exact-head match; preserve actual checks and native publication qualification.
- Record the accepted MIT license and public-repository prerequisite for RedPrism/RedTilde, replace the separate Ghostty Debug ARM64 publication gate with the shared Release matrix, and reconcile formatting/scoped-testing owners with executed rollout evidence.
- Restore the pinned vcpkg tool, ports baseline and platform dependencies before every hosted native build role; preserve incomplete cache state, share the bootstrap with legacy callers, and retain native child diagnostics through shared engine v1.0.4.
- Fix permanent-delete item throughput to include recursive removals and display its variation in the hosted graph; distinguish proven read-only blockers from access-denied failures, allow task-scoped repeat consent for matching read-only items, and keep options before OK/Cancel with Cancel rightmost. Add focused rate, repeat-consent, and button-order coverage.
- Start the authorized I55 unified CI implementation across all six RedSalamanders projects. Refresh default-branch identities, hosting/security prerequisites and active owners; preserve the current toolchain and record unavailable private hosted/security capabilities as open acceptance gates. Implementation and hosted qualification remain in progress.
- Record the selected common CI policy for all six RedSalamanders projects: compiler-free PR formatting/tooling, meaningful-input classification, five-minute main batching, native x64/ARM64 test-enabled Release and a global test gate before production Release/ZIPs, manual extended qualification and publication, a DxUi SDK ZIP, winget for five applications, and non-building dependency/security monitoring through a versioned shared engine. The indexed I55 plan records decisions, alternatives, implementation slices and acceptance scenarios; implementation has not started.
- Align the Terminal rollback contract check with all eight required notices while
  retaining the five-lane upgrade evidence requirement. Record fresh build and
  focused consumer evidence for the corrected dependency graph and integrate the
  ARM64 native Zig build fix without importing private repository history.
- Integrate the pending 7zip 26.5, curl 8.23.0, SQLite 3.54.1 and existing libjpeg-turbo 3.2.0#1 updates using one matching October 22 vcpkg tool/registry snapshot; retain the audited AWS SDK/CRT overrides and existing dependency features. Keep the ARM64 AWS compatibility overlay on the same aws-c-common 1.0.3 source as the registry, and use the compiler/port overlays in hosted installs with matching cache identity. Candidate dependency builds and consumer qualification remain required before merge.
- Record the dependency integration qualification and its exact I54 archive admission; retain failed receipts, environment skips and separately owned Full, platform and performance holds.
- Restore the sealed Terminal test bytes, keep the eight-notice rollback check in
  the active Ghostty suite, and verify the CI install argument array and pinned
  vcpkg executable without relaxing historical integrity or install-failure checks.
- Fold changelog fragments on `main` after merge, identically in DxUi, RedSalamander, RedXe, RedPrism, RedTilde and RedMonitor. A change keeps its fragment and never edits `CHANGELOG.md`, so parallel pull requests no longer conflict on the changelog. `Tools/Submit-ChangelogFold.ps1` folds the default branch in a temporary worktree and opens a fold pull request, never touching the caller's checkout. PrePush (`Test-Changes.ps1 -Mode PrePush` compares with `origin/main` unless `-BaseRef` is given) and the CI `migration-guards` job (`HEAD^1` for a pull request, the replaced tip for a push) refuse any `CHANGELOG.md` change that is not an exact fold of fragments already merged. Folding now flushes its staged changelog before publication and decodes it as strict UTF-8, a removal that fails after publication says how to finish, reparse checks cover the repository root and everything below it instead of the folders above, and the fold's lock and stage files are ignored by Git. AGENTS.md, the README files, the Tools map and inventory, the Changes specifications and the reviewed PR workflow digest in `Tests/test-scopes.json` follow the new rule. Validation: the shared behavior suite passes all 27 cases inside the Changelog Pester adapter, including the PrePush runner fixture with this repository's `Test-Changes.ps1`, and the tool inventory, specification inventory, tooling governance, documentation drift, scoped testing, workflow policy and harness source contract checks pass. No native build or test was run: the workflow and runner edits classify as full under `Tools/validation-impact.json`, so the full local gate and the first hosted run of the new CI step remain pending.
- Windows ARM64 builds of the Ghostty terminal runtime now use the native aarch64 Zig 0.17.0 toolchain
  (`zig-aarch64-windows-0.17.0.zip`, SHA-256 `0a59d91fa1cb40cf068e9b0954434ce973500c7a2ea749f1e01af62cdab52d26`),
  locked beside the x86-64 archive. The builder, its runtime identity and native ARM64 qualification select the
  archive for the machine's OS architecture. Under x64 emulation, Zig 0.17's first-use maker bootstrap
  intermittently never exited; after PR #149 changed a file hashed into the Terminal runtime cache key, hosted ARM64
  Debug jobs rebuilt the runtime cold, and four of them stalled there, three until the six-hour job limit. Every
  contained builder child is now bounded to 30 minutes, plus 120 seconds for its output to close after exit; a stall
  logs a snapshot of the contained process tree, terminates only that tree and fails the build.
- Integrate current main with the shared native build policy and the qualified API4 DxUi source, preserve both parent changelogs and FTP regression controls, and record the developer-requested merge with remaining product/runtime/performance qualification explicit.
- Integrate current hosted-CI repairs with the shared warning/optimization policy, retain strict Curl fixture accounting, and adopt the qualified modern API4 DxUi candidate with ICF-safe payload identities; renewed product qualification remains explicit.
- Keep the executed CI failed-build exit guard test aligned with the verified-source matrix invocation; check extraction bounds and retain both failure and success controls during Ghostty integration.
- Assign the native build-policy follow-up I53 after the parallel CI repair claimed I52, preserving Ghostty's published I51 and all three plans' independent qualification gates.
- Resolve the post-build CI matrix validator through the verified short DxUi source identity; execute the actual workflow gate from a foreign directory in a regression test instead of rebuilding a legacy full-hash path.
- Classify CI's injected vcpkg include path as external in pinned DxUi builds while preserving compiler/SDK include defaults and the zero-warning gate for first-party code; add real native compilation controls in the governed sandbox.
- Repair Full tooling checks for Pester 3 collection membership and ordinary compiler/linker profile isolation from the ambient Embedded recovery format; preserve the caller environment and independent negative controls.
- Record the final zero-warning six-build matrix, preserve the interrupted-profile Rebuild and Curl diagnostic limits, and keep actual application focused/Full qualification and measurements explicit.
- Curate byte-preserved, digest-bound Curl fallback/310-check diagnostics and the retained managed-host timeout, with explicit limits separating them from native application Full qualification and paired performance evidence.
- Require all 310 expanded Curl Entry checks in the native FileOps host while retaining Copy's 142-check expectation; keep interrupted-profile recovery governed by a matching full-solution rebuild.
- Synchronize the performance contract with proved passive-fallback conservation and its refusal/corruption controls, and document the pinned registry history required by normal vcpkg restoration.
- Account only for proved same-session EPSV-to-PASV fallback announcements, retain zero unexplained retirements and complete accepted-transfer conservation, and add refusal/corruption/cap controls. Remove implicit small-reply pacing on owned fake FTP control sockets while preserving the complete corpus, explicit stalls, contents, statuses and deadlines; native/Full requalification remains required.
- Add an exclusively owned data-port refusal fixture that exercises real libcurl EPSV-to-PASV fallback, exact listing output and passive-announcement/accepted-transfer accounting. Keep the large Copy fixture's existing limits and assertions while investigating C11's original extra announcement.
- Remove per-row general formatting from the fake FTP server's repeated directory listings while retaining the exact LIST/NLST byte oracles, 4,097-file corpus, passive-listener assertions and existing deadlines. This addresses measured fixture overhead; the separate intermittent C11 passive announcement remains under investigation.
- Add bounded, session-specific FTP fixture command traces for the unresolved extra passive announcement in native Copy traversal qualification; preserve all listener, content, completion and deadline checks. Native reproduction and repair qualification remain pending.
- Resolve the installer mirror test through the shared short DxUi source locator and verify its full Git HEAD before importing tool modules. Document the real pinned source/version-database prerequisites, preserving the strict Full skip gate and the existing history-dependent archive exception. Candidate qualification will serialize complete Full profiles after retained overlapping MSBuild fixtures were correctly refused.
- Wait for the Find help overlay's actual first paint in its command selftest, within a bounded shared message-pump wait, before checking first-frame opacity and scrim. A single 10 ms pump turn could finish before paint dispatch; all visual assertions remain intact, with elapsed/message diagnostics added. The original ASan failure is retained and candidate qualification remains pending.
- Record the current native profile and pinned-archive policy audit, qualified native builds and explicit remaining runtime, performance and integration gates.
- Update the active shared-theme extraction plan to follow the common /Wall, /WX-disabled, zero-warning policy while retaining its SDL, external-header and analysis checks.
- Register the build-policy follow-up as I50 in the machine-readable WIP table and record the console/path contract's reviewed implementation and test anchors. Keep current-source native/runtime/performance qualification separate from this specification alignment check.
- Forward explicit alternate-volume File Operations opt-in through the scoped Full and focused entrypoints, preserving the disabled default, exact configured sandbox restriction and separate authorization for new drive-root initialization. Exercise the real wrapper in child processes with and without the flag.
- Supply the real native and pinned-archive policy files to the compiler-host restore fixture and verify their identity fields, keeping the long Git path, explicit host overrides, API/toolchain refusals and caller-environment restoration checks.
- Preserve genuinely long Git metadata coverage after shortening DxUi source folders by sizing the restore fixture from its complete path, and restore the tooling README's exact module inventory. The existing over-260-character assertion and restore/environment checks remain enforced.
- Force the real retained Move's finished-before-summary boundary through the existing worker pause point, verify recovery stays unavailable there, and release the pause through RAII before requiring the published identities and original recovery journey.
- Wait for the real Move's exact completed-summary publication before checking retained-source recovery eligibility. Keep every identity, clipboard-consumption, disposition and action assertion, retain the existing deadline, and record detailed terminal diagnostics for failures.
- Isolate the seeded ASan heap-overflow probe behind a noinline function so MSVC's ARM64 volatile notice can be annotated at its effective definition scope. The allocation, out-of-bounds accesses and expected-failure detector remain unchanged; compiler controls retain the failing statement-scope and zero-warning definition-scope results.
- Clarify that first-party proof-of-concept builds follow the common zero-warning `/Wall` policy, and record the pinned library's completed native and desktop qualification separately from pending application qualification.
- Scope the ARM64 volatile-model notice to the ASan seeded heap-overflow probe's intentional accesses, preserving sanitizer instrumentation and expected-failure detection.
- Preserve FolderWindow's intentional ARM64 member-alignment padding with a class-scoped notice annotation. Narrow RedConfigure's old project-wide volatile notice exception to its external future/PPL include, which also covers imported test builds; require Release-only global metadata and retain the spillover negative control.
- Lock DxUi API4 at 1f385ee013189e967ad5298f2311801a066de2c7 for the native warning/Release folding policy. Preserve the consumer API boundary and restore matching headers/archive through the normal entrypoint; complete product qualification is tracked by the indexed native policy plan.
- Use the canonical owned test-support include in the test-enabled Web viewer and keep the NT export warning annotation adjacent to its exact typed binding in ls3. Debug builds retain Edit and Continue; the first compiler-PDB write failure is retained for a clean ordinary-profile rerun.
- Preserve RedConfigure's existing documented ARM64 PPL warning exception in evaluated policy checks, with an independent control rejecting spillover into other projects. The shared additional LTCG exception remains Release-only.
- Bring the FlipSequentialDiscard, ls2 and ls3 diagnostic samples under the zero-warning /Wall policy with canonical includes, explicit configuration guards and reviewed ntdll ABI casts. Production and sample build qualification remains tracked in the build-policy plan.
- Unify native builds on /Wall without /WX and require zero diagnostics before accepting success; align Debug /ZI and ASan /Zi, enable Release-only /OPT:ICF, print green artifact/log links with quoted launch commands, and shorten consumer DxUi source/output folders while preserving complete collision-checked identities. Native qualification remains tracked in the active build-policy plan.
- Retain the independently published I50 main-review plan and index the native build-policy follow-up as I51 when synchronizing current main documentation; preserve both plans and all changelog entries.
- Preserve the published Ghostty 1.4 plan at I51 and move the native build-policy follow-up to unused rank I52 while integrating current main; both qualification plans retain their open gates.
- Preserve every desktop restoration condition after integrating Ghostty main while removing a duplicate same-thread predicate already included in the saved identity check. Keep the original source-contract assertion and both independent observation/containment cases unchanged.
- Reject Ghostty P4 snapshot paths that alias either mutable output before any
  publication. Cover the previously accepted overlay-review path and its
  normalized case variant, preserving both descriptor and snapshot evidence.
- Validate saved Ghostty P4 descriptors before overlay rebinding. Add an explicit
  replacement snapshot path for regenerated schema-2 descriptors while preserving
  legacy evidence; reject wrong candidate identities, changed dependency bindings,
  mutable-path aliases and paths outside the candidate root. Cover the original
  schema-1 failure and recovery with behavioral regression tests.
- Reconcile Ghostty 1.4 qualification and main's documentation changes under
  the distinct I51 integration record. Record native platform and portable
  evidence, preserve failed initial local results, and keep individual suite
  qualification separate from complete repository Full and release approval.
- Correct ViewerPE qualification's read-only desktop check for hosted controls
  owned by another process or thread. Capture root and focus identities
  independently and accept exact automatic restoration without granting any
  additional restoration-write authority. Add noninteractive counterfactuals
  and a source-contract guard; retain the original failed run separately.
- Verify the Ghostty 1.4 runtime on native ARM64: clean first-run upstream C-ABI,
  Zig and ABI-manifest qualification, Debug Terminal and command contracts,
  production Release and portable smoke all passed with original reports,
  receipt histories and package identities retained. Both current PR platforms
  passed; separate local viewer coverage and failure follow-ups remain open.
- Retain the native Ghostty product's Debug and Release receipt pointers,
  immutable receipt records and toolchain identities from their canonical profile
  directories. Keep external test-root evidence in its separate artifact.
- Publish native Ghostty qualification evidence from one owned sandbox root,
  with a byte-verified copy of the tested runtime identity. Reject stale or
  mismatched evidence before upload. ARM64 upstream execution passed cleanly;
  its first upload failed because the artifact mixed workspace and sandbox paths.
- Interactive PrePush validation continues when PR delegation leaves no early standalone entries. Empty, interactive-only and mixed scheduler remainders are covered by regression checks.
- Keep successful Git stderr warnings out of Ghostty candidate metadata parsing,
  while displaying warnings and preserving diagnostics from failed commands.
  Real Git stream and nonzero-exit witnesses cover the CI long-path failure.
- Keep Ghostty native qualification's local cache outside its source checkout so
  Zig 0.17 launches generated tools with absolute paths from external package
  directories. A captured-output reproduction fails with the prior layout and
  passes with this layout; ARM64 upstream qualification still requires a clean
  successful run.
- Keep the Ghostty native qualification seed as complete command-line arguments
  across both Zig versions. A real child-process argv check covers the modern
  single-option branch and the legacy two-argument form.
- Initialize the native Ghostty qualification crash-dump registry parent on
  fresh runners without replacing existing settings. Keep per-executable keys
  exclusive and clean up only keys created by the run.
- Reuse Zig's compiler bootstrap within one authenticated Ghostty dependency-fetch
  session, then remove its owned cache on success or failure. Preserve every
  package, archive and license check, with cold, warm and failed-fetch coverage.
- Ghostty builds report native command, lock and output-drain progress. The native ARM64 workflow can collect time-bounded build-only diagnostics under a separate check name without publishing qualification or starting product acceptance; ARM64 qualification remains open.
- Ghostty candidate review handles long Windows paths within checkouts without changing Git configuration; runtime staging checks cover the Aro and Pixels notices added by the 1.4 upgrade. Qualification remains pending native ARM64 and repository gates.
- Retry bounded, guarded Ghostty compiler-cache cleanup after transient file
  locks, preserving the original bootstrap error when cleanup also fails.
  Keep native failure uploads within acquired scratch and pass the fixed seed
  explicitly to both upstream test runners.
- Preserve existing Ghostty dependency caches across the Zig 0.17 upgrade by
  giving its canonical archives distinct filenames. Add a regression guard
  against cross-generation download-name collisions; source and content hash
  checks remain strict.
- Integrate libghostty-vt from Ghostty 1.4.0 with Zig 0.17.0, a complete locked
  dependency closure, eight staged notices, and a rederived Windows overlay
  preserving clipboard and placement limits. Update candidate evidence, closed
  package staging, paired performance checks and native ARM64 qualification.
  Local validation is recorded in I50; native ARM64 and shipping qualification
  remain required before release approval.
- Reconcile deferred viewer and terminal plugin entries with current disabled-ID settings during refresh, so an old module cannot override a later enable or disable choice. Add repeated lifecycle coverage in both directions with real unload probes, live-owner refusal, recovery after retirement and catalog cleanup; focused native and hosted validation remain required before merge.
- Archive source-bound Debug, Release and ASan runtime-repair qualification with unchanged assertions: repeated service/writer, settings/thumbnail/theme, terminal/disclosure/quiet-boundary, complete Curl and multiple-folder checks, plus supported viewer checks. Preserve independent failures and a rejected Debug-only Release selection; retain the existing source guard by moving its explanatory comment before the loop. Hosted x64/ARM64 main qualification remains pending.
- Added an indexed, lead-verified review of the main merges from 2026-10-18 to 2026-10-28 (PR #142 source snapshot and PRs #143-#145): production-readiness verdict, findings by severity with file references and verification labels, simplification opportunities, ordered remediation slices and owner questions. This documentation-only change implements no fix; qualification and remediation remain open.
- Make repeated CI fixtures preserve their original behavior and acceptance gates across independent invocations.
  - Flush and reset only the owned test app's coordinator lineage before deleting or seeding a fresh settings fixture; retain every same-case stale-source, backup, coalescing and immutable-snapshot check. Establish a 48-DIP thumbnail baseline before the original 96-DIP transition and restore its original size.
  - Retain an independent real 16-theme catalog control that fails the original loop. Pair each theme burst with its inverse and balance the tail: all 240 commands, resource limits, animation assertions and the System end-state assertion remain, with an added 120/120 direction count.
  - Exercise the existing owned-volume refusal and operation-path controls in the ordinary nonactivating remediation case as well as the optional F7 benchmark. Fresh native and hosted qualification remains pending.
- Repair remaining hosted runtime regressions with unchanged acceptance gates.
  - Preserve viewer/Terminal kind across deferred unload and let enabled instance creation retry the safe unload sweep after the last old owner retires; retain busy refusal while an old owner remains.
  - Keep viewer harness children console-free with restricted, bounded stdout/stderr capture and exact stream witnesses. Observe an already restored cross-thread child focus independently from permission to write restoration state, and retire ViewerWeb callbacks through the production unload gate.
  - Make optional-backend VLC HUD keyboard coverage deterministic while retaining its real focus and available-backend playback checks.
  - Reserve bounded Local provider worker capacity for competing jobs and give every scheduler stream its own state. Preserve the independent-volume byte, overlap and timing gates; resolve only validated test-owned VHDX child operation paths.
  - Serialize every FTP fixture listing row with the same wire bytes and bounded decimal sizes, retaining all 142 original checks and adding a maximum-size oracle. Keep all wide-directory, transfer, ownership and deadline gates.
  - Pin the documentation Terminal through its normal unopened factory before probing exports, drain and resample the final warm-quiescence boundary with an independent late-paint control, and report Find-sort snapshots after their actual waits. Native and hosted qualification remains pending.
- Isolate captured console children from interactive consoles and their parent's console-control lifetime while retaining suspended Job assignment, bounded independent stream capture, deadlines and descendant containment. Strengthen the existing native child-process contract with an actual console-state probe and retain duplicate search-service exit/output diagnostics. The original helper fails the new console check; Debug and ASan each pass ten repetitions of all three focused runner/writer cases (30 checks per profile). Broader local and hosted runtime qualification remains pending.
- Hold the notified test hotkey through its foreground handoff, then release it with scoped failure cleanup; keep the 500 ms bound and every ownership, focus and registration check. An independent native dispatch witness rejects the original early release. Preserve the failed control and the ten-pass ASan durable-store repetition receipt; current hosted qualification remains required.
- Isolate every durable-store mechanics invocation in a fresh owned child directory, preserving prior fixture evidence and every immediate cleanup, retained-reader, reparse, limit and concurrency assertion. Keep read-only native case inventory outside the desktop lease while retaining admission and restoration for actual UI tests; focused regression controls verify both routes. Broader native qualification remains pending.
- Keep deferred Full validation running when only interactive standalone entries remain: handle an empty cheap-work selection under strict-mode PowerShell, with actual-runner regression controls for empty, interactive, mixed and real deferred plans. Entry membership, desktop admission and acceptance requirements are unchanged; native qualification remains pending.
- Use the existing Win32Callback hook helpers for the warned foreground handler and its independent dispatch witness, preserving the migrated product's ban on comctl subclass APIs. The witness restores its outer hook before forwarding and verifies the exact original warning procedure and clean hook state. All three migration/surface guards pass locally; native and hosted qualification remains pending.
- Keep the foreground test helper self-contained by including Windows before common controls in separate blocks. The preceding complete x64 Debug Rebuild and all 309 source, scoped, specification and archive controls passed without skips; final native and hosted qualification remains open.
- Keep Batch Rename's existing deferred-delete ownership through synchronous test settling and reject results after queued closure, with real blocked-provider snapshot/flush regression controls. Validate staged and committed historical-artifact moves at their new paths with rename detection disabled, preserving all archive limits. Supply the foreground helper's common-control link dependency and preserve the unchanged transactional source guard. Native and hosted qualification remains pending.
- Dispatch warned foreground hotkeys through the owned warning window procedure and independently verify that boundary in the native admission test. Preserve the existing 500 ms bound, ownership/refusal checks and scoped cleanup. Retain the unresolved hosted rollback failure with exact disposition, deletion and directory diagnostics; the immediate cleanup assertion remains unchanged and native/hosted qualification is still pending.
- Make ViewerImgRaw tests wait for the UI-applied final decode result rather than startup alert clearing. Prove the distinction with a gated TIFF provider read, retain all original decode, orientation, ownership, resource and warning checks and the eight-second deadline, and require a decoded PNG image. Record the successful corrected archive inventory; ARM64 hosted and final consumer qualification remain open.
- Bind scoped PR coverage to the reviewed complete-history checkout and archive migration tests. The existing Suite PR profiles and local runtime obligations remain; pending hosted checks do not establish acceptance.
- Preserve the original archive grandfathering boundary after the history-free import through a parentless baseline of unchanged, already-public pre-contract blobs. Keep size and identity gates for every later edit/addition, fail closed without baseline ancestry, check committed changes against origin/main, and execute the real inventory check in full-history hosted clones. Add committed, staged, worktree and unrelated-baseline rejection tests.
- Avoid repeated normalization of canonical MTP paths during large enumeration and recovery, retaining exact identities and the existing 4,096-object/two-second guard. Expand path alias/content coverage and keep preview teardown separate from the foreground handoff's focus budget. Retain original failed ASan receipts alongside focused Commands, search and FTP qualification evidence.
- Use the existing WIL handle owner for the directory-cache race fixture's events, preserving resource cleanup without new compiler warnings.
- Retain directory invalidations received during enumeration so an older snapshot cannot hide newly created archive files. Keep Batch Rename timer cleanup safe after host teardown, configure settings children without changing the pumping parent's environment, and qualify owned foreground handoff with a temporary registered hotkey. Add deterministic race, refusal and cleanup controls; full local and hosted qualification remains required.
- Repair remaining hosted runtime causes: keep the private settings-child parent responsive within its existing deadline, admit Batch Rename mode switches only after current preview completion, and preserve empty-grid clipboard no-op semantics.
  Reduce transient theme-resolver graph/name allocation without changing graph results or performance guards; retire private rollback names through their owned handles, and recover a rejected native MFT enumeration through complete tracked-root traversal while malformed-data errors still fail.
  Native controls retain existing behavioral assertions and add blocked-provider, held-reader and enumeration-rejection negative controls. Current-source runtime and hosted qualification remains required.
- Harden the speed-prompt test channel with typed message tokens, operation checks and synchronized shared responses. Reject malformed requests without mutation, retire admission before handled DxUi destruction, and cover active-admission shutdown and every short/normal layout capture without relaxing existing assertions.
- Repair hosted native validation without reducing test coverage, assertions or performance gates.
  - Preserve short status/control and missing-pipe fallback while allowing cancellable Search queries to wait for a busy listener; count connection time in operation deadlines and rebuild unavailable-journal indexes only from tracked roots.
  - Reserve scheduler capacity separately from four-file transfer concurrency, seed deterministic animation/long-note fixtures, and admit only a validated test-owned alternate volume with the original byte, overlap and timing gates.
  - Adopt qualified DxUi revision 881e5d5 for stationary-pointer keyboard menu selection, use its public retained-tree compaction API, and align ViewerSpace with the canonical Windows header boundary.
  - Prepare and restore owned-modal capture admission on the UI while WGC runs on the interaction worker; require worker refusal, eligibility, unchanged non-APPWINDOW bits, successful captures and exact restoration.
  - Enforce notified foreground ownership and retain process diagnostics, exact plugin assertion failures and failed qualification receipts.
  - Repair scheduled long-path checkout, display/sandbox lifecycle, pinned compiler/dependency prerequisites and artifact consumption while preserving strict attestation, native exit propagation, five-repeat shuffle and sanitizer checks.
- Align the PR formatter-policy regression with the checksum-pinned PowerShell installer, retaining ARM64, suite, permission and native formatting gates while keeping legitimate Python requirements outside the formatter job independent.
- Correct canonical Markdown fence recognition so line-leading triple-backtick inline code and tab/four-space indentation cannot hide following unindented missing links; real backtick and tilde fences close only with whitespace after the matching delimiter run. Add link, heading and inventory regression controls, preserve zero-to-three-space top-level admission and retain tilde info containing backticks.
- Reject reparse points at owned guidance roots and their ancestors before enumeration by reusing the canonical repository path guard; cover ordinary discovery and three junction boundaries with unchanged target witnesses and owned-link teardown.
- Unlink formatter regression fixtures' owned junctions in guaranteed teardown without following or removing their targets, preserving the original and staged witnesses and allowing canonical test-run evidence archival.
- Harden formatter installation with canonical guarded output paths and atomic publication under an exclusive cache lease; resolve offline wheels against the PowerShell location once and verify/extract the same open stream. Add regression coverage for junction redirection, publication-time substitution, differing process locations and competing installs.
- Install the checksum-pinned native formatter through PowerShell without Python/pip; verify cached bytes and preserve the previous executable when package or version validation fails.
- Repaired agent/skill ownership, callback, forensic and validation guidance; consolidated personal plan execution into one maintained workflow with compatibility routes, refreshed advisory roles, and added guidance reference/module-pin regression coverage. Cross-project fixes and independent fixture results are recorded in I49; native runtime qualification is not implied.
- Keep temporary capture admission styles on the owning UI thread and restore them after cross-thread capture workers retire. Timeout cleanup continues pumping within a separate bounded budget, preserves the original failure deadline, and has an event-gated late-worker regression control.
- Admit owned non-activating windows to Windows Graphics Capture on Server by borrowing and restoring the app-window style before frame capture; preserve activation, pixel/layer and negative-color assertions and verify style restoration. Replace coarse sleeps in S3's fixed 3-ms fake latency with owned one-shot high-resolution waits, add latency-fidelity controls, and retain all request counts and performance thresholds.
- Point RedMonitor contract and adoption-plan links to its merged main branch so retiring the delivery branch preserves documentation navigation.
- Added an indexed cross-project agent and skill audit with independently reviewed red-team findings, per-skill dispositions, read-only validator probes, and prioritized recommendations. Guidance repairs and native/runtime qualification remain outside this documentation-only change.
- Preserve shared browser-creation serialization across profile resolution and drain any queued consumers when test-profile admission fails. The existing viewer lifetime guard, actual profile readbacks and resource bounds remain in force.
- Preserve ViewerWeb's existing lifetime guard while resolving the browser profile, and balance initialization state on profile rejection before starting environment creation. Existing browser-isolation and resource assertions remain unchanged.
- Pass a validated sandbox profile explicitly to WebView2 in test builds, including loaders that ignore a late environment override. Reject invalid test overrides before starting browser creation, retain actual profile readback checks, and keep ordinary application profile behavior. The original ASan regression cluster remains green at b5ea0d679; current-source qualification follows this repair.
- Initialize Windows Runtime explicitly for owned-window test captures, preserving the caller's COM apartment and releasing capture objects before balanced cleanup. Preserve every image, ownership, activation and resource assertion; report the exact failing API and desktop context. Local focused ASan qualification is green at b5ea0d679, while hosted x64 capture item creation remains a retained failed receipt pending this repair.
- Prioritize ViewerSpace's terminal update tail before another published projection; retain the 200,000-file fixture's deadline and transport limits. Express the owned small-work-area capture control in DIPs, retain all layer witnesses, and report exact capture stages, child exit codes and cold theme handle counts. Current affected qualification remains pending; earlier failed receipts remain failed.
- Corrected native search regression discovery and ARM64 compiler-identity fixtures, retained nested Ghostty lock rejection diagnostics on affected PowerShell versions, and improved owned-window capture portability and hosted-native failure diagnostics without changing existing data, resource or timing limits.
- Accept workflow-discovered VS18 MSBuild executables in custom installation roots by validating their actual version, invariant binary identity and standard host layout. Reject wrong layouts, other executables and missing files; keep the required MSVC 14.52 policy intact. Retain the hosted-path predecessor failure and add a real relocated-binary regression.
- Wait for hosted MSVC provisioning through the existing contained streaming-process launcher and use its actual exit result, accepting only success or reboot-required 3010 before verifying the required tools. Preserve argument boundaries, a 45-minute bound and installer logs. A delayed GUI regression covers 0/3010/failure exits and Unicode/spaced paths; the initial pre-compilation CI failures remain recorded.
- Retain the qualified source snapshot and focused migration evidence: six build profiles, all eight original ASan regressions, 51 native checks without failures/skips, three real ETW roundtrips and real ASan rejection passed. A fresh public checkout verified source equality, absence of private commit history, immutable archived-plan ancestry and the exact public DxUi pin. Full runtime reruns were explicitly omitted; release/manual qualification remains open.
- Require a measured disclosure rectangle when revealing an exact pending task for real input tests: a focused offscreen card retains its UIA provider, so provider existence alone cannot prove pointer visibility. Preserve the original scrolling, pointer and timing assertions; retain all eight original ASan passes and the failed Debug predecessor separately.
- File-operation task focus now updates Enter/Escape authority from the same published task and prompt generation immediately, including UIA and inspection return after another task completes. Regression coverage checks exact A/B default and cancel bindings without dispatching a frame; original return and timing assertions remain intact. The failed predecessor and six build receipts are retained; current focused qualification and public migration are pending, with Full runtime reruns omitted at the user's request.
- Prepare pending task disclosure tests through the existing exact-task scrolling lookup, preserving all native focus, identity, decision and timing assertions. Record pre-reveal visibility and resolution HRESULTs; retain the failed predecessor order and passing isolated control. Full runtime reruns were omitted at the user's request; focused repair and migration validation remain open.
- Reduce temporary NTFS seed bucket overhead with modest entry-map density and explicit bucket-count diagnostics. Retain the rejected Release resource comparison and all 54 focused passes, including the original Close limits and ASan object-boundary checks; original resource admission and final validation remain required.
- Bound ViewerSpace final free-threaded D3D device retirement to three module-wide owners while preserving synchronous HWND and UI resource teardown; strengthen held-worker, capacity and drain tests. Preserve ASan object-boundary and ended-lifetime detection in native seed scratch storage. Retain focused seed admission evidence; final validation and migration remain open.
- Replace rejected temporary NTFS seed pools with packed small-allocation scratch storage, ordinary child buffers and synchronous borrowed USN parsing; strengthen Unicode, rejected-record reset, alignment and lifetime checks. Retain the failed bounded-pool measurements; paired resource admission and final validation remain open.
- Restrict temporary native-seed pooling to requests up to 256 bytes and chunks up to 1024 blocks, allowing growing large buckets to return through ordinary upstream ownership. Preserve the rejected default-pool timing/memory receipts and the original baseline; native correctness passes do not waive its measured memory regression.
- Reuse temporary native-seed pool blocks during map and child-list growth, keeping all storage confined to the seed thread and ordinary new/delete upstream ownership. This avoids retaining every intermediate allocation as a monotonic prototype would; paired Release memory and native timing qualification remain required.
- Pool temporary native NTFS seed nodes, names and child lists for one seed pass, copying retained root entries into independent ownership before the pool is released. Preserve native MFT/journal routing, hardlink detection, corruption bounds and the service's original readiness watchdog; extend Unicode V2/V3 and arena-parser coverage and retain ASan/Release timing and memory baselines. Candidate qualification remains pending.
- Require ViewerSpace's dense-files drawing test to observe the current presented layout before checking its unchanged draw and LOD assertions; add captured per-resource teardown and NTFS seed-stage timings and preserve the complete failed ASan Full. The 100 ms close limit, 60-second warmup watchdog and final migration qualification remain open.
- Avoid per-row display-string formatting and redundant UTF-8 copies in ViewerSpace export preparation while preserving its timestamp policy and original lifetime deadlines; add exact exported timestamp checks and retain ASan/Release baselines for paired validation.
- Keep ViewerPE export diagnostics within the standalone harness boundary by selecting the existing JSONL capture environment before startup, retain the initial linker failure, and preserve all original export and lifetime predicates.
- Retain the failed ViewerSpace export lifetime baseline and unchanged-binary reproduction, and record admission, readiness, state and bounded preparation metrics while preserving every original gate, close, retirement and output assertion; repair and full qualification remain pending.
- Isolate each ViewerPE test process from a running application's WebView2 profile, fail closed when the owned sandbox profile cannot be configured, and verify the actual browser profile alongside the unchanged HTML/PDF security, navigation and byte-bound assertions. Retain the failed Full and unchanged-binary isolation controls; final qualification remains pending.
- Keep cold search requests responsive while background indexing owns a volume: SQLite-authoritative fallback bypasses the optional memory cache, and legacy no-wait queries scan live on cache-lock contention. Preserve exact results, fallback reasons and the controlled 500 ms regressions.
- Repair inspection-return keyboard authority from the restored current control and add owned warmup-lock regressions for both no-wait query modes; retain existing action, focus and latency assertions. Full qualification remains pending.
- Keep search-service status responsive during cold index seeding and bind popup keyboard actions to the validated inspection-return task; repair repeated breadcrumb setup, observe admitted native transfer phases, and retain strict memory/close/concurrency guards with measured ASan warmup plus live-allocation bounds. Final native qualification remains pending.
- Preserve strict ASan qualification assertions while recording theme retention memory, actual transfer-phase concurrency, breadcrumb action readiness and ViewerSpace teardown stages; add a controlled busy-volume status regression and retain failed broad/replay evidence. Production repairs and final qualification remain open.
- File-operation cancellation tests now prove completed and undispatched roots from locked terminal/dispatch state instead of file bytes and a timed settle. Separate serial and two-worker Local Copy/Move controls retain exact storage, retained-source and summary assertions; failed broad and repeated Release baselines remain recorded, with revised-source qualification pending.
- Drain UI work queued during warm-render polling before declaring quiescence, with a controlled native queued-paint regression. Preserve the original no-op scroll's zero-paint assertion and timing budgets; passing replays do not explain the original failed Full, and final broad/platform qualification remains required.
- Retry deferred file-system unload once after all manager-owned aliases retire, so ordinary settings refresh keeps quiescent shared providers available while preserving external-owner and worker vetoes. Add a native refresh/retained-owner/recovery regression and precise gallery acquisition diagnostics; final broad and platform qualification remains required.
- Decline application foreground requests before entering User32 while the test harness holds its no-activation guard. Preserve normal interactive Win32 behavior, logical control focus and strict foreground observation; retain the real-input predecessor gallery failure for regression validation.
- Keep static New File documentation captures independent of real filesystem targets by separating their invented display path from name-validation input.
- Batch search progress count deltas at existing callback boundaries and terminal exits, preserving exact accounting, query results, cancellation and callback errors while preventing per-item diagnostic log growth.
- Repair merged-source validation fixtures: scan current production owners, retain checked-cursor ordering across formatting, distinguish a missing repeated-Move source, pump the original placement deadline, and render static utility scenes through the guarded presentation entry point.
- Apply the pinned native formatter and include ordering to the migration source snapshot. All 299 changed native files pass the configured check; formatted files retain their include sets and non-whitespace code bodies.
- Preserve the existing 133-file protected Done baseline in a parentless documentation-only commit and bind inventory/drift checks to that immutable snapshot. Fresh clones of the migrated repository keep archived-plan protection without importing DualTail history or changing protected document bytes.
- Repair the integrated specification inventory: index the active MSVC qualification owner, correct the RedMonitor delivery-evidence link and point consumer ownership evidence to the pinned header and offline verifier instead of the removed bundled viewer project.
- Prepare the RedSalamanders/RedSalamander snapshot migration: bind hosted test coverage to the destination and follow the recorded origin default branch for scoped comparisons, preserving explicit base overrides and local coverage when CI equivalence is unavailable.
- Integrate the final independent RedMonitor client adoption with MSVC 14.52, preserving compiler/debug policies and no-follow test cleanup. Consolidate the ARM64 AWS workaround under Build/vcpkg-ports with exact compiler and architecture guards and retain all previous qualification failures pending fresh merged-source validation.
- Complete pinned RedMonitor staging closure, production/test-mode propagation and portable resource smoke; keep legacy Preferences and installer identities. Validate active resource roots from Git inputs, preserving ignored independent checkouts.
- Share only the pinned RedMonitor header and MIT notice; remove viewer build/test/installer targets, normalize existing module providers, discover the independently installed Release helper and keep Debug Preferences on its Release 7.0 settings profile.
- Preserve real HRESULT results in File Operations self-test interface queries instead of treating WIL boolean try_query_to results as HRESULTs; this fixes the native compiler warnings and makes interface-admission failures observable.
- Scope an ARM64 aws-c-common compiler workaround to hash_table.c and MSVC 19.52.37025, based on isolated failing /O2 and passing /O2 /Ob0 probes; bind the overlay to dependency evidence and retain native ARM64 runtime/performance gates.
- Keep retained test evidence relocatable: retire the offline RedMonitor control junction after its negative assertion, use relative Compare fixture symlinks, and unlink the owned search junction after its case. Preserve target bytes and diagnostic metadata; keep archive rejection of absolute or escaping links unchanged. Remove the extracted viewer latency executable from the consumer inventory contract.
- Retire owned Commands fixture junctions after their original assertions so failed and passing runs can be archived without following absolute links; retain target data and exact desktop-restoration guards. RedMonitor Preferences cases passed in the broad Debug attempt; unrelated qualification failures and owner-deferred Release/package gates remain open.
- Reconcile build/installer contracts, settings guidance, onboarding and agent skills with the independent RedMonitor project: consumer builds verify one pinned header/license and packages contain no viewer. Keep Release qualification and packaging explicitly owner-deferred.
- Verify the pinned RedMonitor client before every direct first-party C++ project build, including plugins without Common references; exclude resource-only/external projects and add real MSBuild admission/tamper controls. Correct the debug-icon inventory to the remaining application-owned asset.
- Keep nested deployment builds on Full's canonical embedded compiler-debug policy and assert the resulting receipt; route the vendored RedMonitor client and lock through the full affected build/test closure, transfer standalone viewer coverage ownership, and label the historical bundled-viewer capture.
- Apply Full's embedded debug policy to existing native compile items, including explicit ASan metadata, and identify the shared SearchTextHelpers parallel-compiler exception by canonical path; verify effective metadata after every import across all six profiles while preserving normal Debug Edit and Continue behavior.
- Preserve exact vendored client/license bytes and upstream ARM64 port patch context through Git checkout; scope whitespace handling to these imported inputs while retaining their integrity checks.
- Keep the ViewerPE parent message queue responsive while it waits for contained children, reject splitter input over a foreign surface, and fail selftest startup when artifact rotation cannot safely complete. Preserve the expected red timer and locked-file receipts; final qualification remains pending. Align the verification presentation fixture with known-byte admission and retain an unknown-byte negative control.
- Correct the consent fixture's Move context, add the EFS Copy refusal control, isolate fake-MTP journals and add parent-message and artifact-rotation regressions. Expected failing regression receipts and final qualification remain distinct; no timeout or original failure is relaxed.
- Align the 7z provider fixture with its existing dual-separator contract and expand gallery, splitter and consent diagnostics. Keep the current failures open pending cause repairs and final profile validation; preserve alternate-volume admission checks and all original assertions.
- Align compiler-remediation fixtures with typed FileOps actions, deletion accounting and Copy label placement; clean owned Commands junctions and add gallery foreground and ViewerSpace gesture diagnostics. Focused and full qualification remain pending; failed receipts remain retained.
- Make synthetic-root SQLite startup-lifecycle coverage independent of backing-volume MFT size through the existing scoped traversal-seed test control; retain its 15-second limit, require conservative persisted currentness, and keep native MFT/journal coverage on the default path.
- Keep the real Stop HUD shown and reachable above the delayed loading overlay while media replacement owns the player on its worker; test actual visibility, layout and sibling order alongside cancellation and close.
- Keep Stop visibly available during media preparation and cover actual player-owned submission/delivery failures, coalesced recovery, keyboard cancellation, and retained-window close without relaxing UI-return budgets.
- Move VLC media creation and replacement to the existing module-pinned worker with exclusive state ownership, one latest pending selection and cancellation-aware completion; preserve player reuse, drawable lifetime and strict publication timing, with a held-worker interaction regression and worker-stage diagnostics.
- Handle the overwrite-preservation fixture WIL interface query as Boolean availability, preserving the real BindObject HRESULT and reporting E_NOINTERFACE when the interface is unavailable; retain the strict sharing-violation assertion.
- Suspend hosted progress motion for paused, waiting and decision-blocked tasks without changing unknown-progress semantics; add a direct enabled/indeterminate regression and attribute VLC UI playback stages while preserving the existing responsiveness limit.
- Preserve Preferences focus and edited preview across theme refresh, and qualify real selection, painted-state and posted-command completion with unchanged timing and resource limits.
- Repair repeated clipboard-admission fixture identities, Boolean COM-query guards and Find keyboard selection setup; preserve duplicate-admission refusal, add no-follow Compare link cleanup with exact-byte controls, and expose precise disclosure/focus and delayed-preview regression evidence.
- Qualify the API-4 DxUi selection-relayout repair at an exact local backport pin, retaining the original optimizer-study pin and remote publication as separate provenance/lifecycle evidence.
  - Use the canonical process-owned no-activation observer for F7 admission checks, with foreign desktop activity recorded outside measured admission spans and transient owned activation still rejected.
  - Retire test-owned breadcrumb/durable-store junctions through no-follow cleanup before run archival; retain their targets and all original failed runs.
- Reconcile stale clipboard-admission, Copy-progress capability and external Monitor source guards; retain richer UIA failure diagnostics while investigating the remaining Full-suite failures. Final native and platform qualification remains required.
- Restore factory-default shortcuts in the live settings snapshot after Preferences Apply/OK while keeping the saved document pruned.
  - Retain exact UI Automation failure state and model-generation diagnostics for Issues-pane selection tests.
  - Align Copy progress fixtures with typed file/folder observations and explicit complete-size availability; retain generic Move discovery coverage.
  - Make source/spec contract guards tolerate formatting and require restart-card action coverage to observe the painted Dismiss control.
- Retire each of the five completion-recovery test scenarios' own retained result before the next File Operations family, preserving strict idle-state checks and completed-result assertions.
  - Distinguish Copy capability limits from generic Move item progress in popup fixtures.
  - Derive the ViewerSpace rejected-export fixture from the selected sandbox boundary even when the checkout is inside that sandbox.
- Restore MSVC 14.52 ARM64 dependency compilation with a source-scoped AWS hash inlining workaround, preserving the upstream pin and source hash. Exact compiler reproductions and CMake scope controls are retained; native ARM64/S3 performance remains a separate gate.
- Prepare and verify the required MSVC 14.52 toolchain in active Windows CI, with read-only local checks and refusal controls; hosted installation and native ARM64 runtime results remain separate qualification gates.
- Require MSVC 14.52.x and explicit Release /Gy /GL /OPT:REF with full LTCG; forward matching WPO and exact tools into the adopted DxUi archive using a separate policy fingerprint. The active build-policy plan retains validation and measured baseline/candidate evidence.
- Start the independent RedMonitor extraction with an exact dependency boundary and source-free compatibility build paths; retain launch, settings, installer and broader runtime qualification as explicit WIP gates.
- Add the ViewerSpace workspace polish: visible discovered/shown totals, a compact inspector, path copying, session exclusions, one Layout control, current-folder type/age exploration, reviewed host-owned cleanup and bounded CSV/JSON export. Keep settings in global Preferences, add provider-aware focus/other-pane host actions, and record remaining allocation-data and qualification gates in the owning specifications.
- Add an interactive ViewerSpace future-workspace proposal with synthetic data: persistent discovered/shown totals, compact selection details, reversible exclusions, one layout control, filtering/color/weighting, reviewed cleanup, Problems and export previews. Browser interaction checks and the production prototype build validate this review artifact; native implementation, host integration and performance qualification remain open in the single ViewerSpace roadmap.
- Defer ViewerSpace same-session growth comparisons and reconcile the completed product interview into selected delivery slices, explicit deferrals and capability/measurement prerequisites. Refresh WIP routing and remove stale undecided labels without claiming application implementation or new runtime qualification.
- Select explicit Mark matching items for ViewerSpace cleanup review, snapshotting included real filter targets without deleting or automatically extending marks. Exclude synthetic/unknown and excluded items, deduplicate nested marks and preserve review plus the existing host confirmation/workflow; application implementation remains pending.
- Select an optional current-folder age filter alongside ViewerSpace name/type filters, with explicit date basis and unavailable/completeness handling. Preserve own-Modified defaults, retained scope and filter-versus-exclusion semantics without silent rescans; application implementation remains pending.
- Select an explicit ViewerSpace Open folder in other pane action where supported by the host, alongside Focus in pane, without a dedicated mouse or keyboard shortcut. Preserve existing gestures and host capability/focus policy; application implementation remains pending.
- Select Advanced grouping for technical ViewerSpace scan, cache and retention settings while keeping everyday settings simple. Preserve all configured values, defaults, compatibility keys and validation/persistence semantics; automatic retuning and application implementation are not part of this planning update.
- Select an optional Size on disk map mode for ViewerSpace while preserving normal Salamander Size as default. Require reliable allocation data, explicit unavailable coverage, distinct metric labels, exclusion-aware totals and stable identity for unique hard-link attribution; implementation/runtime qualification remain pending.
- Select compact ViewerSpace scan-rate status and show remaining time only when reliably supported, omitting it otherwise. Preserve discovered size/counts, explicit scan phases and bounded observation updates without invented percentages; application implementation remains pending.
- Select less intrusive ViewerSpace scan priority while minimized, restoring usual priority when shown without changing worker count. Require explicit scheduling-state ownership/restoration and measured foreground/background responsiveness, throughput and cancellation; application implementation remains pending.
- Select optional File count weighting for the ViewerSpace map while retaining normal Salamander Size as default; label count-based areas/shares clearly, respect exclusions and keep measured bytes separate. Automatic depth remains unchanged; application implementation/runtime qualification are pending.
- Select largest-item retention at ViewerSpace detail limits, summarizing smaller retained items as Other while preserving exact totals, counts and existing memory limits. Require coherent demotion, bounded identity/reference handling and skewed-order qualification; application implementation remains pending.
- Select bounded ViewerSpace subtree reuse when widening to a parent and incremental updates after host file operations, with explicit freshness indicators and full rebuild. Require trustworthy identity, exact totals, bounded overlapping storage and remeasurement of uncertain outcomes; application implementation/runtime qualification remain pending.
- Select ViewerSpace scan priority for the folder being explored, with guaranteed progress elsewhere and unchanged worker/admission limits. Require exact totals, cancellation/generation safety and separate visible-folder latency/fairness evidence; application implementation remains pending.
- Select an expandable ViewerSpace file-type breakdown with sizes, file counts and current-folder filtering; respect calculation exclusions and explicitly retain unclassified/summarized detail and denominators. Whole-scan search remains deferred; application implementation and runtime qualification remain pending.
- Select a ViewerSpace Problems list reachable from the scan-status count, with unreadable-folder, scan-limit and provider-error reasons plus actions to locate affected items. Preserve exact summary counts, disclose capped detail and keep administrator rescanning out of scope; implementation/runtime qualification remain pending.
- Retain ViewerSpace Escape behavior after focused popup/filter handling: cancel an active scan and close when idle, without an additional completed-scan confirmation. This resolves the close-protection proposal; application behavior is unchanged.
- Retain ViewerSpace drill-in, Up, Back/Forward and existing Ctrl+wheel navigation for the polish scope; explicitly defer continuous zoom/pan and competing new gestures. This records a product decision without changing application behavior.
- Keep ViewerSpace nested detail automatic and defer an extra manual maximum-depth control for the selected polish scope; preserve existing geometry, retention and responsiveness budgets. Additional map metrics remain separate proposals; application implementation is unchanged.
- Retain fast current-folder name search for ViewerSpace polish and explicitly defer whole-scan search or rescans for summarized names; preserve visible scope/completeness and separate filtering from calculation exclusions. This records product scope; implementation and runtime evidence are unchanged.
- Prioritize large local SSD/NVMe project folders and network/cloud/device workloads for ViewerSpace polish validation with separate matching evidence cohorts. Select explicit current-view CSV/JSON export with exclusion, aggregation and unavailable-detail labels; implementation and runtime qualification remain pending.
- Record the ViewerSpace screenshot/source UI review and serial product decisions: readable discovered size, compact selection details, Copy path, reversible session-only calculation exclusions, one layout control, manual reviewed host cleanup and optional type/age colors. Keep Salamander Size with optional accurate disk-size details; decline persistent scans, a volume bar, administrator rescan, Git status and worker reduction. NTFS/search-service scanning is research-only; documentation checks have zero blocking findings and application implementation/runtime qualification remain pending.
- Consolidate ViewerSpace planning into one roadmap with delivered work, remaining qualification and deferred proposals; remove superseded checklists and continuation state, preserve original evidence, and route unrelated investigations to a separate qualification plan. Specification ownership/link validation has zero blocking findings; application code and runtime qualification are unchanged.
- Preserve completed and interrupted test runs beneath marked sandbox evidence with verified same-volume archival and crash-recovery records; archive abandoned runs instead of deleting unique witnesses, retain owner/link/disk safety checks, and publish final artifact navigation.
- Confine the ReFS index self-test to its authorized marked Compare sandbox, skip a selected non-ReFS root without searching another volume, and retain source guards and native coverage; complete the owned watch callback type before its state owner.
- Require explicit user authorization for each exact project-specific `.Perf` root, keep other generated output inside approved workspaces, and preserve evidence and live references during artifact cleanup.
- Update the Theme Gallery Workbench prototype to Vite 6.4.4; keep its lockfile pinned and validate the production build.
- Record the reviewed I43 shared-theme runtime plan and its coordination rules; implementation, consumer adoption and qualification remain explicitly open.
- Resolve explicit relative Changes roots against the current PowerShell location; regression coverage verifies validation, preview and folding leave a different process-directory checkout untouched.
- Keep new entries under Unreleased when a released heading uses a tab separator, and terminate an owned timed-out tooling fixture child tree before cleanup. Add independent released-heading and process-timeout regressions, and preserve the concurrent top-level drive-root guidance layout.
- Standardize the Changes workflow across DxUi, RedSalamander, RedXe, RedPrism and RedTilde with shared validation, safe folding and behavioral fixtures. Fold before PrePush/final handoff and immediately after integration, even for one fragment; retain native and product qualification as separate gates.
