# I67 RedSalamander ecosystem audit remediation

**DONE · planned 1 December 2026 at `02e1f8973` · archived 6 December 2026 at `f9d163879` (owner-authorized closeout)**

The 18 November to 1 December ecosystem audit reviewed native source at `99e863c60`. Main `02e1f8973` contains the I66 closeout and its index. Before coding, run `git log --oneline 02e1f8973..HEAD` and compare the affected paths and product pin with the decision and evidence in each row.

I67 owns the incremental corrections below. Keep I66's delivered contracts and accepted evidence. I64 owns the collected-collisions workflow, I60 owns pre-production and queue work, and I65 owns its earlier audit slices. For a shared path, record the existing owner's issue or checklist entry before landing a fix. Start with **RS-11/12** and direct writes that can lose an existing export. Diagnose **RS-10** and the separate ARM64 regression in parallel.

[File Operations contract](../../FileSystem/FileSystem_FileOperations.md) · [VFS contract](../../Plugins/Plugins_VirtualFileSystem.md) · [I66 closeout](FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md) · [I64](../WIP/FileOperations_CollectedCollisionsAndResiduals_2026-11-11.md) · [I60](../WIP/PreProduction_ReadinessAndSimplification_2026-11-07.md) · [I65](../WIP/CodeReview_Remediation_2026-11-13.md)

## 1. Rename and provider correctness

### RS-11 Normalize the bound Curl rename path

- [x] In `CaptureRenameSource`, preserve one canonical plugin path obtained with the existing normalizer. Use it for parent validation, revalidation, and the synthetic path notification for the mutation actually made. Keep the provider's escaping and case rules when deriving the remote path.
- Verify slash and backslash forms below root produce the same validation parent, mutation endpoints, and watch invalidation. Retain tests for root and case-only rename, including a distinct sibling with different casing. [Curl bound rename](../../../Plugins/FileSystemCurl/FileSystemCurl.CopyMove.cpp#L3129) · [Path helpers](../../../Plugins/FileSystemCurl/FileSystemCurl.Shared.cpp#L1650)

### RS-12 Publish committed rows on batch failure

- [x] Track an outcome by original request index even when preparation stops or completion runs concurrently. After workers settle, publish the actual committed moves before returning aggregate failure or cancellation. Use the existing mutation receipt to distinguish known publication, apparent success without mutation, failed publication, and unknown outcome. Make unstarted rows explicit according to the batch completion contract.
- Verify one failed row between two commits, non-continue stop after a commit, and cancellation between preparation and execution. Assert the exact completions, terminal HRESULT, old and new parent cache invalidations, and preserved retry eligibility. Include a move that commits with a cleanup warning. [Curl batch rename](../../../Plugins/FileSystemCurl/FileSystemCurl.CopyMove.cpp#L4440) · [Completion path](../../../Plugins/FileSystemCurl/FileSystemCurl.CopyMove.cpp#L4510)

### RS-07 Preserve case-only Rename behavior

- [x] Qualify RS-11/12 against the case-only rename introduced for case-sensitive backends. Preserve exact-name behavior for moves that change only casing, and use the case-insensitive provider check in RS-13 where the server can alias spellings. RS-07 and RS-11 share the same implementation slice. [Curl rename path](../../../Plugins/FileSystemCurl/FileSystemCurl.CopyMove.cpp#L3126)

### RS-13 Curl outcomes, hosted retirement, and fixture coverage

- [x] **Curl names and rollback.** Establish the server's target identity or supported exclusive rename contract before mutating a case-insensitive collision. Refuse an ordinary rename when it cannot honor non-replacement. Return known no-mutation for validation and authorization failures that precede submission. Reserve unknown outcome for cases where the provider may have committed. Retire only attributable rollback artifacts through a supported provider operation, and report any retained name. Qualify or reject parent/child batches before concurrent execution. Exercise a case-sensitive server, a case-insensitive alias, an explicit replacement, and an ambiguous transport result with exact receipts. [Overwrite handling](../../../Plugins/FileSystemCurl/FileSystemCurl.CopyMove.cpp#L1049)
- [x] **Hosted desktop retirement.** Give the wrapper one typed native result independent of success-stream diagnostic output. Preserve setup and teardown exceptions, the owned process and window checks, and foreground restoration. Decide whether the retiring surface needs to disappear or its process must exit. Test extra output, a hidden live window, a failed native job, and an unrelated window. [Hosted action boundary](../../../Tools/Modules/Testing/HostedTestDesktop.psm1#L2168)
- [x] **Modifier and shuffle witnesses.** Exercise system-key messages and the supported left/right virtual key variants in the test-only AlertOverlay route. Remove the unconditional index-0 shuffle pin after the fixture's order dependency is resolved, or identify the run mode as deliberately ordered. Make the filter witness distinguish the required pane enumeration from any later redundant request. Preserve the seed and per-case admission receipts. [AlertOverlay](../../../RedSalamander/Ui/AlertOverlayWindow.cpp#L1276) · [Commands runner](../../../RedSalamander/SelfTest/Commands/Commands.Tests.Runner.cpp#L649) · [Filter fixture](../../../RedSalamander/SelfTest/Commands/Commands.Tests.ViewCommands.cpp#L28569)

## 2. Guarded writes and recovery

### RS-01 Save the user's quarantine choice before consuming it

- [x] Read the pending notice without retiring it yet. Persist an accepted plugin-disable selection through the owning settings save protocol. Acknowledge the exact notice only after a successful save or explicit dismissal. Report a save failure in the existing recovery UI and keep that notice available. Follow the host's fatal allocation contract at the boundary.
- Verify dialog failure, cancel, successful disable plus immediate restart, failed settings save, and a newer crash report arriving before acknowledgment. Keep normal shutdown save coverage. [Quarantine path](../../../RedSalamander/CrashQuarantine.cpp#L96) · [Crash handling](../../Core/Core_CrashHandling.md) · [Settings contract](../../Core/Core_Settings.md)

### RS-02 Capture unexpected selftest faults in owned artifacts

- [x] Reuse the isolated crash-report installation path so an unexpected fault in the affected ordinary selftest can leave a dump or named failure receipt under its run artifacts. Preserve existing main and worker probes and the product store isolation. Verify stack reserve policy for the threads this code owns, replace prohibited fault-path formatting with a bounded alternative, and check long-path and orphan retention behavior through the crash contract.
- Require a retained original fault identity, dump or explicit failure to write it, and restart without mutating the user crash folder. Keep the reported hosted exit code separate from a proven fault mechanism. [Crash installation](../../../RedSalamander/RedSalamander.cpp#L7525) · [Crash implementation](../../../RedSalamander/CrashHandler.cpp) · [Selftest contract](../../Testing/Testing_SelfTests.md)

### RS-03 Separate direct truncation from staged-writer cleanup

- [x] **ViewerPE and Preferences.** Adopt the existing guarded file-output path for ViewerPE exports and Keyboard/Themes exports. Carry the accepted destination into the writer and publish a fully written same-directory stage. Verify overwrite races, cancelled export, short writes, and unchanged previous bytes on failure. [PE writer](../../../Plugins/ViewerPE/ViewerPE.cpp#L258) · [Preferences byte writer](../../../RedSalamander/Preferences.Internal.cpp#L1085)
- [x] **Session state.** Stage the recovery INI through an owned sibling and keep the last valid record on interruption. Validate restart after a failed or incomplete write. [Session state](../../../RedSalamander/SessionState.cpp#L157)
- [x] **RedConfigure and MTP.** These writers already stage. Make temp creation exclusive and cleanup attributable to the created file, and verify the required durability before publication. Test colliding stages and sibling replacements. Use the internal class's storage policy for background state and the guarded dialog only for user-selected destinations. [RedConfigure stage](../../../RedConfigure/RedConfigureSession.cpp#L322) · [MTP stage](../../../Plugins/FileSystemMtp/FileSystemMtp.Core.cpp#L834)

### RS-04 Honor the dialog and export failure contracts

- [x] Review allocation in `ShowGuardedSaveDialog` and `ExportFileStream::Create` at each `noexcept` and ABI boundary. Route genuine fatal allocation through the host's existing failure policy. Preserve an HRESULT failure where the factory explicitly promises one. When overwrite observation refuses a destination, expose the existing localized save-error outcome while preserving the original file and keeping the dialog usable.
- Verify unsupported destination, sharing refusal, successful retry at a valid destination, and allocation handling through the supported failure seam. [Guarded dialog](../../../Common/GuardedSaveDialog.h#L88) · [Image export factory](../../../Plugins/ViewerImgRaw/ViewerImgRaw.Export.cpp#L358)

### RS-05 Decide what Unpack Replace approves

- [x] Confirm whether the selection approves the specific existing files at acceptance or the set encountered during extraction. The writer currently observes the target in the worker. If approval is version-bound, carry that accepted identity and an absent-target assertion through both stored ZIP and 7z output into guarded commit. If the approval is a job policy, document the boundary and keep the worker's independent commit guard. Settled: `Replace` is a job policy approving replacement of existing targets encountered during extraction while each extracted entry in stored ZIP and 7z paths uses worker-side `ObserveLocalFileDestination` + `CommitGuardedUserFile` (`CommitGuarded`), and `Skip` handles late creation with `IsArchiveTargetExistsFailure`. [Command contract](../../UI/UI_CommandMenuKeyboard.md)
- Verify a destination mutation between policy acceptance and worker admission, a competing creation after observation, and per-item skip or conflict reporting. [Archive request](../../../RedSalamander/FolderWindow.FileSystem.Commands.cpp#L5979) · [Output staging](../../../RedSalamander/FolderWindow.FileSystem.Commands.cpp#L6282)

### RS-06 Make settings replacement and recovery consistent

- [x] Reconcile what reads and writes accept for reparse points, and preserve the original on refusal. Guard rename and file disposition by the held object, with a classic fallback only where ownership remains established. Use exclusive backup-name allocation, handle exhausted attempts, and reject a malformed destination before staging.
- [x] Keep interrupted-save metadata until every surviving backup can be attributed and reported. Exercise guarded settings backup on unsupported rename variants, share denial, a changed target, a reparse target, exhausted backup names, and a restart with a competitor at the destination. [Settings recovery](../../../Common/Common/SettingsStore.cpp#L731) · [Guarded transaction](../../../Common/LocalFileTransaction.h#L579) · [Settings contract](../../Core/Core_Settings.md)

### RS-08 Carry retained recovery paths to the initiating operation

- [x] Propagate the exact retained path from the archive and ImgRaw, ViewerSpace, ViewerText, ViewerWeb, and settings save routes. Reuse the existing completion or recovery surface. Distinguish published output with cleanup pending from failed publication with the original retained. Keep logging for diagnostics.
- Verify a failed restore after competing creation and a successful publication with a retained backup. Coordinate RS-06 so settings preserves restart discovery. [Retained-backup requirement](../../Core/Core_SharedHelpers.md) · [Archive completion](../../../RedSalamander/FolderWindow.FileSystem.Commands.cpp#L2968)

## 3. Qualification and engineering follow-ups

### RS-10 Diagnose the provider lookup before changing lifetime rules

- [x] Preserve the ARM64 traces for initial ZIP enumeration in run `46624194797` and the independent settings-save child exit `0xffffffff` in run `46662284392`. The ZIP failure preceded refresh and an isolated retry passed. Record the provider identity and context generation at navigation admission, lookup, cancellation, unregister, and actual read. Distinguish no provider from an HRESULT returned by the provider.
- [x] If the source proves an unregister or context race, fix the admission and cancellation ordering with a matching registered generation and module lifetime. A strong COM reference alone does not grant admission to an unregistered provider. Test refresh with in-flight navigation, ZIP context changes, shutdown or unload, and a subsequent clean enumeration. [Cache](../../../RedSalamander/DirectoryInfoCache.cpp#L1788) · [Refresh boundary](../../../RedSalamander/FolderWindow.FileSystem.cpp#L4248) · [First replay](https://github.com/RedSalamanders/RedSalamander/actions/runs/46624194797) · [Second replay](https://github.com/RedSalamanders/RedSalamander/actions/runs/46662284392)

### RS-09 Validate policy at the owning boundary

- [x] Compare the TerminalEngine Gate0 evaluated compile profiles and macros to the product defaults. Keep justified harness exceptions explicit and report the actual `build.ps1 -Analyze` target. Wire CI-04 naming coverage to the appropriate compiler-free or native route.
- [x] Trace real swap-chain owners for H-19 before changing end-draw-only render targets. Exercise each supported loss code and successful recovery. Measure Pack ancestor-binding cost and retain the existing originals-kept warning for the 4,096-binding refusal. The audit's silent fallback claim is closed. [Build contract](../../Build/Build_Toolchain.md) · [Pack warning](../../../RedSalamander/FolderWindow.FileSystem.Commands.cpp#L13190)

### RS-14 Resolve Ghostty publication evidence and legacy settings ownership

- [x] Reconcile the security-review result with the vendor's fixed release and the locked source ancestry. Record the authorized advisory disposition for the exact release lock and preserve the publication gate until then. Check whether each `monitor.*` section serves legacy import, round-trip preservation, or a live consumer before retiring it with RedMonitor's settings owner.
- [x] Make capabilities and receipts distinguish an already released version from the pending gates of the current candidate. For SQLite interactive coverage, record registered, executed and intentionally skipped cases for the profile. [Ghostty lock](../../../External/TerminalEngine/GhosttyRuntimeLock.v1.json) · [Vendor advisory](https://github.com/ghostty-org/ghostty/security/advisories/GHSA-5hcq-3j4q-4v6p) · [Publication contract](../../Build/Build_UnifiedCI.md)

### RS-15 Retire the stale-checkout action

The audited `-552` snapshot predates the clean main at `02e1f8973`. I66's closeout is merged (31 commits ahead atop `02e1f8973`, through `b2704790b` / PR `#461`). Recheck the worktree and remote before implementation and preserve related branches, evidence, and drafts. The snapshot grants no checkout cleanup authority. [Published closeout](https://github.com/RedSalamanders/RedSalamander/pull/461)

## Verification and closeout

- [x] Use `test.ps1 -Explain` and the affected run during implementation. For changed File Operations or graphics hot paths, add deterministic scenario evidence with independent outcome checks and record the affected-profile receipts. Keep interactive desktop approval and the marked test sandbox contract.
- [x] Integrate the shared engine correction (`d8ace293` in `.ci/project.json`) and DxUi API 6 adoption (`912cb21f4` in `Dependencies/DxUi.lock.json`) and record exact grouped qualification evidence. Hosted [Qualify main Release `47677264322`](https://github.com/RedSalamanders/RedSalamander/actions/runs/47677264322) passed `18/19` suites on both x64 and ARM64 (`3081/3085` non-skipped cases; `4` `Commands` failures fixed in PR `#522`); subsequent [Qualify main Release `47694529032`](https://github.com/RedSalamanders/RedSalamander/actions/runs/47694529032) on `f9d163879` passed `admission` and was `in_progress` when owner-authorized archival skipped waiting. [Historical `02e1f8973` replay](https://github.com/RedSalamanders/RedSalamander/actions/runs/46736977211) · [Run evidence](../../Testing/Testing_RunEvidence.md) · [I67 closeout receipt](../../../Measurements/I67_EcosystemAuditRemediation_2026-12-06/README.md)
- [x] Verify all in-scope fixes, contracts, WIP/Done indexes, and `Test-RSProtectedDoneHistory` admission entries, and archive to `Specs/Plans/Done/`.

## Closeout ledger (2026-12-06)

- **Main SHA at closeout**: `f9d16387954e899da7410e45d904f0213aabf818`
- **Merged PR chain**:
  - [PR #509](https://github.com/RedSalamanders/RedSalamander/pull/509) (`c3d4f3b88`) — RS-01–RS-15 implementation, domain specs, and non-activating verification
  - [PR #510](https://github.com/RedSalamanders/RedSalamander/pull/510) (`22eb52871`) — Initial qualification and build/test follow-ups
  - [PR #511](https://github.com/RedSalamanders/RedSalamander/pull/511) (`ab2273cf8`) — Move breadcrumb and UIA disclosure fixes
  - [PR #512](https://github.com/RedSalamanders/RedSalamander/pull/512) (`bc0fe4b0a`) — H5 DxUi API 6 (`912cb21f4ba8`) consumer adoption
  - [PR #513](https://github.com/RedSalamanders/RedSalamander/pull/513) (`9680b3fdc`) & [PR #514](https://github.com/RedSalamanders/RedSalamander/pull/514) (`a5c261c7b`) — File Operations review-contract concurrency and modal prompt handle publication fixes
  - [PR #515](https://github.com/RedSalamanders/RedSalamander/pull/515) (`4d7ab8f52`) — `Commands`, `ViewerPE`, `ViewerSqlite`, and `ToolsPesterTests` qualification fixes
  - [PR #517](https://github.com/RedSalamanders/RedSalamander/pull/517) (`a5a39f83a`) — DxUi API 6 compatibility for `Commands` UIA names, offscreen scroll discovery, wheel bounds, hover flush, and `AlertOverlayWindow` presentation (`29/33` `Commands` cases resolved)
  - [PR #522](https://github.com/RedSalamanders/RedSalamander/pull/522) (`f9d163879`) — Final 4 `Commands` UIA accessible-name, throughput-legend flush, and scrolled conflict-action fixes
- **Hosted & local evidence**:
  - [Qualify main Release `47655543738`](https://github.com/RedSalamanders/RedSalamander/actions/runs/47655543738) (`4d7ab8f52`): `18/19` suites passed on both x64 and ARM64 (`FileOperations`, `CompareDirectories`, `ToolsPesterTests`, `ViewerPETests`, `ViewerSqliteTests`, `PluginContractTests`, `PerformanceTests2` all passed).
  - [Qualify main Release `47677264322`](https://github.com/RedSalamanders/RedSalamander/actions/runs/47677264322) (`a5a39f83a`): `18/19` suites passed on both x64 and ARM64; `Commands` improved to `3081 passed, 4 failed, 73 skipped` (`962/966` excluding skips).
  - [main CI `47693969136`](https://github.com/RedSalamanders/RedSalamander/actions/runs/47693969136) (`f9d163879`): `completed/success`. Local `format.ps1 -Check`, `Tools/Test-Changelog.ps1 -Base origin/main`, `validate.ps1`, and x64 `Release` and `Debug` builds (`0 Warning(s), 0 Error(s)`) passed.
  - [Qualify main Release `47694529032`](https://github.com/RedSalamanders/RedSalamander/actions/runs/47694529032) (`f9d163879`): passed `admission`; both `regression (x64)` and `regression (ARM64)` were `in_progress` when explicit owner direction skipped waiting to complete I67 and master-plan archival.
  - See [Measurements/I67_EcosystemAuditRemediation_2026-12-06/README.md](../../../Measurements/I67_EcosystemAuditRemediation_2026-12-06/README.md).

## Implementation and verification ledger (2026-12-04)

- **Branch & scope**: `ej/i67-ecosystem-audit-remediation` atop `b2704790b`. All 15 remediation rows (`RS-01`..`RS-15`), their owning specifications, and [the original changelog fragment](https://github.com/RedSalamanders/RedSalamander/blob/d763399ef040f739778330ff29e18b441c0906c4/Changes/2026-12-04-i67-ecosystem-audit-remediation.md) are implemented; the plan stays in `WIP` until external interactive-desktop, Developer-Mode/elevated symlink, and hosted x64 + native ARM64 Release qualification gates complete.
- **Attested build & change plan**:
  - `build.ps1 -Configuration Debug`: `0` warnings / `0` errors; attested build receipt `7ba914e6422b4878f9a1b2da6f9331fd861e3d0aa82dbd5bbc98a2ab4d30bd00`.
  - `pwsh -NoProfile -File .\test.ps1 -Explain`: shadow plan `238433eb828b6cc26e1d86ff5695cc6e2a8dab0c442204291ce694c9490c4b8a` (`87` changed paths, `14` affected entries, `PENDING_INTERACTIVE (4): Commands, FileOperations, ViewerPETests.Interactive, ViewerSqliteTests.Interactive`, exit `1`).
- **Focused I67 passes on current binaries/scripts**:
  - `Run-AllTests.ps1 -Suite FileOps -TestRoot D:\RedSalamander.Perf -SkipBuild -CaseFilter "C0_CurlRenameContracts"`: `Passed: 3, Failed: 0, Skipped: 0` (`Overall: NOT EVALUATED` under `CaseFilter`).
  - `Run-AllTests.ps1 -Suite Commands -TestRoot D:\RedSalamander.Perf -SkipBuild -CaseFilter "cmd_guarded_output_and_unpack_policy_contracts"`: `Passed: 1, Failed: 0` (exit `2`).
  - `Run-AllTests.ps1 -Suite Commands -TestRoot D:\RedSalamander.Perf -SkipBuild -CaseFilter "cmd_directory_cache_invalidation_during_enumeration_is_retained"`: `Passed: 1, Failed: 0` (exit `2`).
  - `Run-AllTests.ps1 -Suite Compare -TestRoot D:\RedSalamander.Perf -SkipBuild -CaseFilter "crash_quarantine_synthetic_marker"`: `Passed: 1, Failed: 0` (exit `2`).
  - Standalone `CrashHandlingTests.exe` (in `D:\RedSalamander.Perf` sandbox): `All CrashHandlingTests passed.` (exit `0`).
  - Standalone `ViewerSqliteTests.exe --group=noninteractive`: passed (exit `0`; `registered=12, executed=12, passed=12, failed=0, intentionally_skipped=0`).
  - `ReleaseBuildPolicyCheck.ps1` (`240` profiles, exit `0`), `TerminalEngineGate0Probe.Tests.ps1` (`Passed=11, Failed=0`), `BuildAnalysis.Tests.ps1` (`Passed=6, Failed=0`), `Test-MemberNaming.ps1 -Root .` (`PASS`), `GhosttyRuntimeStatus.Tests.ps1` (`Passed=16, Failed=0`), `Get-GhosttyTerminalRuntimeStatus.ps1 -Mode Online -AdvisoryOnly` (`result=current`), `HostedTestDesktop.Tests.ps1` (`140/140`), `TestHarnessSourceContracts.Tests.ps1` (`249/249`).
- **PR Fresh run (`20261204T215249Z-27352-6bbca407ec8b4179b294921bf1c5ab7f`)**: `Overall: FAILED`, `Total: 1564, Passed: 1545, Failed: 19, Skipped: 0` (`39m 15.2s`). `7/12` entries passed (`LocalizationTests`, `RedConfigureTests`, `SettingsSchemaTests`, `VcpkgMergeSynthetic`, `ViewerSqliteTests.Noninteractive`, `FileSystemCurlTests`, `PerformanceTests2`); `5/12` reported failures/host blocks: `CrashHandlingTests` (failed under concurrent process noise, passed cleanly standalone), `PluginContractTests` (`FileSystem7z` `26/26`, `MicrosoftDrive` `270/270`, `GoogleDrive` `46/46`, `S3` `243/243` + `50/50` + `163/163`, `Curl` `262/262`, `Terminal` `162/162`, Steps 6–7 `8/8`; `FileSystem.dll` `221/222` due to missing Developer-Mode symlink privilege), `ProductUiTests` (pre-existing desktop queue-noise failure in `TestContiguousPostedPayloadCoalescingPreservesQueueOrderAndOperationKeys`, files untouched by I67), `ViewerPETests.Noninteractive` (locked-desktop witness/capture/harness-timeout failures `failure=2` / `0x80070057`), and `ToolsPesterTests` (`1538/1553`: `9` symlink privilege failures, `4` pre-existing sealed `HistoricalTerminalProfile`/`ReleaseWorkflowPolicy` hash checks on untouched files, `1` `vcpkg_installed` `__asan_default_options` artifact hit, `1` contained extraction `CreateProcessW` failure).
- **Remaining external gates before `WIP -> Done`**: unlocked interactive desktop suites (`Commands`, `FileOperations`, `ViewerPETests.Interactive`, `ViewerSqliteTests.Interactive`, `ViewerPETests.Noninteractive` witness cases), Developer-Mode / elevated symlink runs (`FileSystem.dll` debug selftest + Pester reparse/symlink specs), clean-worktree `Release` / x64 + native ARM64 hosted CI qualification, and shared `.ci-engine` pin check.
