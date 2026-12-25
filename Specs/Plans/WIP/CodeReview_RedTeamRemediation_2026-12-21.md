# I70 Five-day red-team audit remediation (2026-12-21)

Status: ACTIVE
Priority: Wave 0 items are pre-merge blockers for `ej/i69-source-removal-continuation`; Wave 1 and Wave 2 follow immediately on `main`; Wave 3 sequences structural and test-hygiene paydown.
Planned-at commit: `040d55aa9cd8ef4bb26f8ccf072f7404707f640b` (`origin/main` at plan creation).
Audit scope: five-day red-team static review covering `35486dbaca402a034d5cc586e40f7417f0b45066..85dac769a8a5f872bd717ce5cf7927f22903bfb8` (`ej/i69-source-removal-continuation`, 8 unmerged commits ahead of `main`, 146 code files, `+28,115 / -5,037`).
Drift check: inspect `git status --short --branch`, `git diff --stat 040d55aa9..HEAD`, and `git diff --stat 85dac769a..HEAD` before implementing each wave; re-verify every file:line anchor against current bytes.

## Ownership and boundaries

This plan sequences verified findings from the 2026-12-21 five-day red-team review without superseding existing domain contracts or roadmap owners:

- [I71](FileOperations_ResidualsAndQualification_2026-12-25.md) owns the remaining Explorer parity and desktop/ARM64 qualification under [I69 product decisions](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#everyday-behavior) `OD-1`–`OD-5`.
- [I60](PreProduction_ReadinessAndSimplification_2026-11-07.md) retains pre-production queue controls (`_queueOrderKey`).
- [I62](ExplicitStateMachines_2026-11-10.md) retains explicit state-machine and lifetime architecture.
- [I4](Operation_Astrolabe_TestContractArchitectureMigration_2026-07-17.md) retains runtime test-contract migration from brittle source-shape tests.
- [I25](FileOperations_S3PathStyleCopyAndHarnessResiduals_2026-09-15.md) retains S3 path-style copy and harness residuals.

All durable behavior belongs in the owning domain specs under `Specs/`, not in this WIP plan.

## Evidence limits

Findings in this plan come from static inspection of diffs, callers, and lifetime boundaries on 2026-12-21. No builds, unit suites, ASan runs, AppVerifier runs, or interactive desktop captures were executed during the audit. Each repair requires focused behavioral tests and the owning suite validations below before closing its row.

---

## Wave 0 — T0 Pre-merge Blockers for `ej/i69-source-removal-continuation`

Resolve all six items before merging `ej/i69-source-removal-continuation` into `main`.

| ID | Severity | Location | Defect & Concrete Fix | Required Regression Coverage |
| --- | --- | --- | --- | --- |
| `RS-RT-01` | High | `RedSalamander/FolderWindow.FileOperations.Popup.cpp:14283-14309`, `RedSalamander/FolderWindow.FileOperations.Popup.h:1080` | **Use-After-Free in `DiscardSourceMatchingNames` modal confirmation.** `ShowConflictOverflowMenu` captures raw `this` into `DxUi::ContextMenu::ShowAsync`. After `ConfirmDiscardSourceMatchingNames(hwnd)` runs its nested modal loop, line `14305` evaluates `! hostLifetime.lock()` (`this->hostLifetime`) before checking `IsWindow(hwnd) == FALSE`, dereferencing freed memory if `WM_NCDESTROY` deleted `FileOperationsPopupState`. `FileOperationPromptDispatchScope dispatch(*folderWindow)` on line `14304` has the same lifetime hazard. **Fix:** capture `hostLifetime` by value and hold a `std::weak_ptr<FileOperationsPopupState>` (or re-fetch from `GWLP_USERDATA` only after confirming `hostLifetime.lock()` and `IsWindow(hwnd)`). | Close/destroy the popup window while `ConfirmDiscardSourceMatchingNames` is open (mirroring `DecisionMirror.cpp:989`), asserting clean exit with no UAF under Debug/ASan. |
| `RS-RT-02` | High | `RedSalamander/FolderWindow.FileOperations.State.cpp:19475-19494, 19547, 28223`, `RedSalamander/FolderWindow.FileOperations.State.Diagnostics.cpp:1485-1491` | **`wil::unique_handle` wrapping `CreateFileW`.** `CreateFileW` returns `INVALID_HANDLE_VALUE` (`(HANDLE)-1`), never `nullptr`. `if (! pin)` and `if (! file)` never detect failure; invalid handles flow into Win32 calls and destruction calls `CloseHandle(INVALID_HANDLE_VALUE)` (violates `wil-raii`, traps under AppVerifier / strict handle checks). **Fix:** replace `wil::unique_handle` with `wil::unique_hfile` at all four sites (`PinVerifiedMoveDestination`, `FinalizeManagedSourceCleanup`, self-test helper, diagnostic log writer). | Force `PinVerifiedMoveDestination` failure under Application Verifier / strict handle checks; assert clean return and zero `STATUS_INVALID_HANDLE`. |
| `RS-RT-03` | High | `RedSalamander/FolderWindow.FileOperations.State.cpp:6222-6242, 6259-6272, 6956, 7251-7262` | **`DiscardSourceSameComparison` breaks subsequent `Apply to all` decisions and conflicts with presets (`80dc1de42`).** On collision 2 (`C2 != C1`), `LoadConflictPolicyGrantLocked` returns `requiresDecision = true` early. Answering `Skip + Apply to all` or `Overwrite + Apply to all` caches via `StoreConflictDecisionLocked` without clearing `Policy::DiscardSameComparison`, so `C2` re-prompts forever while `C1` continues silently deleting sources. With `PresetCollisionPolicy::Skip`/`KeepBoth`, `MatchedConflictRule` disagrees and sets `requiresDecision = true` on every file. **Fix:** clear `Policy::DiscardSameComparison` in `StoreConflictDecisionLocked` when caching an `Apply to all` file-collision decision, and let an explicit user-granted contextual rule supersede `presetPolicy`. | Behavioral tests: (1) `DiscardSourceSameComparison` on `C1`, then `Skip + Apply to all` on `C2`, then verify neither `C1` nor `C2` deletes or re-prompts; (2) `DiscardSourceSameComparison` under active `PresetCollisionPolicy::Skip`/`KeepBoth`. |
| `RS-RT-04` | High | `RedSalamander/FolderWindow.FileOperations.State.cpp:20838-20843` vs `20930-20971` | **`RemoveSourceAlreadyAtDestination` ignores `FILESYSTEM_FLAG_CONTINUE_ON_ERROR` when `! route.snapshot.recycleOperation`.** Upfront Recycle-unavailable routes unconditionally call `RemoveSourceAfterRecycleRefusal` (blocking unattended runs on interactive permanent-delete consent), and when `! route.snapshot.deleteOperation` return `{noRecycle}` with `knownNonCommitFailure = false`, skipping `managedSourceRetained`, `NoteFailure`, and diagnostics (aborting the walk). **Fix:** mirror lines `20930-20971` in the `! route.snapshot.recycleOperation` branch. | Move collision with `route.snapshot.recycleOperation == false` and `FILESYSTEM_FLAG_CONTINUE_ON_ERROR`, asserting no interactive prompt, source retained, error logged, and subsequent items continue. |
| `RS-RT-05` | Medium | `RedSalamander/FolderWindow.FileOperations.State.cpp:20891-20908, 20934-20935, 20959` | **0ms Recycle retry & escalating lock/sharing errors to permanent-delete consent (`12116a8d3`).** `mayBeTransient` retries `E_ACCESSDENIED` / `ERROR_SHARING_VIOLATION` / `ERROR_LOCK_VIOLATION` immediately with 0ms delay (unlike `ProbeSameRootConflictSharing`'s 5×25ms), then escalates persistent lock/sharing errors to permanent-delete consent. Line `20959` always logs `IDS_FILEOPS_NOTE_DISCARD_SOURCE_NO_RECYCLE_BIN` regardless of the actual failure. **Fix:** add bounded cancel-aware backoff for transient sharing/lock retries, never escalate `ERROR_SHARING_VIOLATION`/`ERROR_LOCK_VIOLATION` into permanent-delete consent, and log an error-accurate localized note. | Transient lock clearing on retry succeeds via Recycle; persistent sharing/lock failure settles as retained/failed without offering permanent deletion and emits an accurate note. |
| `RS-RT-06` | Medium | `RedSalamander/FolderWindow.FileOperations.State.cpp:33108-33125` | **Late cancel after all deferred selected collisions complete falsely reports `ERROR_CANCELLED`.** The replay loop never removes completed entries from `deferredSelectedFiles`, so `! deferredSelectedFiles.empty()` overwrites `firstFailure` with `ERROR_CANCELLED` even when every item succeeded. **Fix:** check `remainingSelectedQuestions != 0u` (or track early loop break). | Trigger cancel/stop immediately after the last deferred item completes cleanly; assert `ExecuteOperation` preserves `S_OK` / real completion result. |

---

## Wave 1 — T1 Core File Operations & UI Fixes

| ID | Severity | Location | Defect & Concrete Fix | Required Regression Coverage |
| --- | --- | --- | --- | --- |
| `RS-RT-07` | Medium | `RedSalamander/FolderWindow.FileOperations.State.Runtime.cpp:1023-1026, 1088`, `RedSalamander/FolderWindow.FileOperations.cpp:3108-3115` | **`AdmitPaneTransfer` logs `OperationKind::Copy` for Moves & rejects `CopyOnly` Moves when `>= 128` files selected.** **Fix:** pass `operation == FILESYSTEM_MOVE ? SessionState::OperationKind::Move : SessionState::OperationKind::Copy`; do not bypass the `CopyOnly` Move disclosure on `>= 128` items. | Admit `>= 128`-file fixed-drive Move checking `SessionState::OperationKind::Move` and a `CopyOnly` source triggering disclosure. |
| `RS-RT-08` | Medium | `RedSalamander/FolderWindow.FileOperations.State.cpp:18649, 27143-27158` | **Parallel Move leaves spurious empty source directories.** Sampling bridge-global `managedSourceRetentionGeneration` causes Worker B (clean `dirB`) to observe Worker A's retention (`dirA`) and mark `dirB->complete = false`. **Fix:** return a per-file `bool sourceRetained` from `PumpAndPublishFile`. | `CopyDirectoryParallel` Move where `dirA` retains one source while sibling `dirB` moves cleanly; assert `dirB` is removed and `dirA` is kept. |
| `RS-RT-09` | Medium | `RedSalamander/FolderWindow.FileOperations.State.cpp:18113, 18190-18199` | **`verifiedSmbDeleteSourceRoots` hardcodes `C:\`.** Moves from `D:\`, `E:\`, `Z:\`, etc. silently withhold "Delete this source file". **Fix:** derive the source's actual `<drive>:\` root and verify `GetDriveTypeW == DRIVE_FIXED` + `\Device\HarddiskVolume*`. | Verified SMB Move from a non-`C:` fixed drive (mocked or test root) offers source deletion while still refusing removable/network sources. |
| `RS-RT-10` | Medium | `RedSalamander/FolderWindow.FileOperations.State.cpp:25498-25503, 25546-25553, 25615` | **`RetryCollectedCopyLockedSource` drops `remainingQuestions` and `smbDirectoryChain`; `remainingLocks` counts settled entries.** **Fix:** copy both fields into `attempt` and filter `remainingLocks` by `! entry.settled && entry.lockedSource.has_value()`. | Retry a locked collected source that then collides at destination; assert banner count and remaining-lock counts match unsettled items. |
| `RS-RT-11` | Low | `RedSalamander/FileOperationConfirmation.cpp:59-61`, `State.Runtime.cpp:3694-3698`, `FolderWindow.FileSystem.Commands.cpp:1974-1980, 2061-2065`, `State.cpp:33002-33003`, `Common/LocalFileIdentity.h:3`, `State.Diagnostics.cpp:160-179` | (a) Mixed file+folder confirmation displays a single file path instead of `commonParent`; (b) `DismissCompletedTask(id, true)` hardcodes `partialOutcome = false` instead of sharing `PostCompleted`'s predicate; (c) Change Attributes double-counts failures when both final write and read-only restore fail on 1 item; (d) H-27 `_camelCase` violation on `QualifiedItemPolicy` members `task`/`context`; (e) `Common/LocalFileIdentity.h:3` includes `<Windows.h>` without `WIN32_LEAN_AND_MEAN`/`NOMINMAX`; (f) 9 new `LogDiagnostic` sites (`State.cpp:14954, 20921, 21127, 23443, 23929, 26101, 26121, 32394, 32657`) pass unmapped raw English text absent from `kProducerProblems`. | Focused unit tests for mixed confirmation formatting, `DismissCompletedTask` on retained Move, Change Attributes failure count (`== 1`), `.clang-tidy` cleanliness, and localized Issues-pane mapping. |

---

## Wave 2 — T1 FileSystem & Viewer Plugin Fixes

| ID | Severity | Location | Defect & Concrete Fix | Required Regression Coverage |
| --- | --- | --- | --- | --- |
| `RS-RT-12` | High | `Plugins/FileSystemMicrosoftDrive/FileSystemMicrosoftDrive.cpp:2621-2663` | **Unsynchronized `std::wstring` data race (UB) & unbounded `join()` hang in interactive OAuth.** `listenerThread` mutates `redirectUri` and `authResult.error` while caller polls in a 25ms sleep loop and writes `authResult.error = L"shell_execute_failed"` concurrently; failed `ShellExecuteW` never cancels the loopback listener. **Fix:** synchronize with `std::mutex` + `std::condition_variable` (or `std::promise`), cancel/close the listener socket on `ShellExecuteW` failure, and read/write `authResult` on caller only after `join()`. | Test simulated `ShellExecuteW` failure returns promptly without race/UB (run under ASan/TSan-style checks where available). |
| `RS-RT-13` | High | `Plugins/FileSystem/FileSystem.FileOps.cpp:10034-10044` | **`MatchesGuardedSource` uses case-sensitive path equality against Shell's canonicalized `SIGDN_FILESYSPATH`.** Lowercase `c:\...` vs `C:\...` spuriously fails `RecycleIfSourceUnchanged` with `ERROR_REVISION_MISMATCH` (unlike the batch sink at `:896-912, :11021`). **Fix:** compare with `OrdinalString::EqualsNoCase` and rely on the bound `FileId`/revision check immediately below (`:10046-10072`). | Guarded recycle self-test passing lowercase drive/directory casing and asserting Shell canonicalization passes when object identity matches. |
| `RS-RT-14` | High | `Plugins/FileSystemGoogleDrive/FileSystemGoogleDrive.cpp:4956-4982, 5036-5048, 5331-5333` | **`GoogleDriveFileWriter::SetExpectedReplacement` does not poison writer on mismatch; `Commit` ignores `sizeKnown`; `noexcept` COM methods call `std::terminate()` on `std::bad_alloc`.** **Fix:** latch `_failureStatus` on `SetExpectedReplacement` failure and fail closed in `Write`/`Commit`; require `published.sizeKnown && published.sizeBytes == _position` (returning `ERROR_IO_INCOMPLETE` if already published); catch `std::bad_alloc` and return `E_OUTOFMEMORY` at COM boundaries. | Call `Write`/`Commit` after a rejected `SetExpectedReplacement` and assert failure without overwriting `v2`; test missing `sizeKnown` on `Commit`. |
| `RS-RT-15` | High | `Plugins/FileSystemS3/FileSystemS3.S3.cpp:68-83, 1492-1518`, `Plugins/FileSystemS3/FileSystemS3.Directory.cpp:3618-3624` | **S3 `HresultFromConditionalWriteError` misclassifies HTTP 404/3xx (stranding `.rs-bak-*`); `PutS3ObjectFromHandle` double-allocates up to 128 MiB in `noexcept`.** **Fix:** distinguish `NoSuchBucket`, `NoSuchUpload`, and source `NoSuchKey` from destination precondition errors, map HTTP 3xx to a definitive non-mutating error; stream via a single buffer or `HANDLE`-backed `std::streambuf` and return `E_OUTOFMEMORY` on `std::bad_alloc`. | Extend `RunDebugS3FailureMappingSelfTest` to cover `HresultFromConditionalWriteError` for `NoSuchBucket`, `NoSuchUpload`, source `NoSuchKey`, and HTTP 301/307. |
| `RS-RT-16` | High | `Plugins/FileSystemS3/FileSystemS3.Directory.cpp:407-430, 2873-2905, 3007-3058` | **S3 recursive delete issues 2× `HeadObject` + 1× `DeleteObject` (3N sequential RTTs) and misreports `originalStillPresent = TRUE` on post-delete list failure.** **Fix:** collapse to at most one pre-delete `HeadObject` per object (capturing `versionId` once); mark `progress.indeterminate = true` if the trailing `ListRecursiveObjects` fails after `progress.anyRemoved`. | Fake-S3 test asserting `HeadObject` count == 1 per object and post-delete list failure reports `outcomeKnown = FALSE` / indeterminate. |
| `RS-RT-17` | Medium | `Plugins/FileSystemMicrosoftDrive/FileSystemMicrosoftDrive.cpp:4031-4039, 5399-5414, 7662-7696` | **`FinishPublicationResponse` misclassifies HTTP 404/422/423/507 as indeterminate & leaks upload sessions; `DeleteItemById` masks pre-dispatch auth failures as `ERROR_IO_INCOMPLETE`.** **Fix:** add `404u`, `422u`, `423u`, `507u` to the definite-refusal switch; track `requestStarted` in `DeleteItemById` before reconciling. | Extend fake-Graph final-status loop to include `{404, 422, 423, 507}` and verify session cleanup; verify pre-dispatch OAuth error propagates. |
| `RS-RT-18` | Medium | `Plugins/FileSystem/FileSystem.FileOps.cpp:4773-4781, 7479-7484, 9081-9086` | **`ConfirmDirectCopyMetadataLoss` silently bypasses consent on parent `ERROR_SHARING_VIOLATION`; `CopyDirectoryInternal`/`CopyDirectoryParallel` drop `hadSkipped` on `ERROR_FILE_TOO_LARGE`.** **Fix:** probe volume flags with `FILE_SHARE_DELETE` first and fail closed if loss exists and pin open fails; guard `ERROR_FILE_TOO_LARGE` return with `! hadFailure && ! hadSkipped`. | Regression tests for sharing-violation parent probe and combined `hadOversizedFile + hadSkipped`. |
| `RS-RT-19` | Medium | `Plugins/ViewerSqlite/ViewerSqlite.Engine.cpp:380-402, 467-602, 653-658, 690, 1190-1272` | **Missing `sqlite3_set_authorizer` allows `BEGIN`/`PRAGMA` state mutation on cached connection; uncaught `std::bad_alloc` inside `noexcept` up to 100K rows; 64 KiB stack array `tempDirectory`.** **Fix:** install strict `sqlite3_set_authorizer` + `sqlite3_limit(db, SQLITE_LIMIT_ATTACHED, 0)`; catch `std::bad_alloc` -> `E_OUTOFMEMORY`; allocate `tempDirectory` on heap sized by `GetTempPathW(0, nullptr)`. | Query tests rejecting `BEGIN`, `SAVEPOINT`, `PRAGMA cache_size=1`, and `ATTACH`. |
| `RS-RT-20` | Medium / Low | `Plugins/FileSystemCurl/FileSystemCurl.Internal.h:994-1008, 1060-1085, 1113-1153`, `FileSystemCurl.CopyMove.cpp:1065-1074`, `Plugins/FileSystemMtp/FileSystemMtp.Core.cpp:2357-2398, 2745-2765`, `Common/LocalFileIdentity.h:32-46`, `Plugins/FileSystem/FileSystem.cpp:3727, 7709, 8136-8148` | (a) Curl `noexcept` `std::bad_alloc` in `AddPath`/`Merge`/`Snapshot` and zero-timestamp equality (`0 == 0`) in `MoveOverwriteTargetToRollbackSibling`; (b) MTP `g_activeJournalDevices` permanently locks out a device (`ERROR_BUSY`) if a quarantined WPD worker hangs — acquire only when an overwrite journal exists or for mutating commands; (c) `MakePersistentLocalObjectIdentity` accepts `volumeSerialNumber == 0`; (d) `FILESYSTEM_BIND_MOVE_SOURCE_CLEANUP` over-requests `FILE_WRITE_ATTRIBUTES` (try without on `ERROR_ACCESS_DENIED`); (e) standardize `GetFileBasicInformation` ABI size acceptance across Local/Curl/MTP/7z. | Targeted unit tests for each plugin edge case above. |

---

## Wave 3 — T2 Simplification, Architecture & Test Hygiene

1. **Decompose `RedSalamander/FolderWindow.FileOperations.State.cpp` (34,537 lines, 1.85 MB):**
   - Split into focused TUs: `FileOperations.ConflictPolicy.cpp`, `FileOperations.LocalDistinctness.cpp`, `FileOperations.Bridge.FileTransfer.cpp`, `FileOperations.Bridge.DirectoryWalk.cpp`, `FileOperations.Bridge.CollectedReplay.cpp`, `FileOperations.Bridge.SourceRemoval.cpp`, and `FileOperations.Executor.cpp` (replacing `ExecuteOperation`'s 4,967-line body and 25-ref `QualifiedItemPolicyContext`).
   - Move embedded `#ifdef ENABLE_TESTS` suites (`DebugFileOpsConflictActionPolicyCoverageForSelfTest`, `DebugValidateSharedTransferBudgetForSelfTest`, etc.) out of production `State.cpp` into `RedSalamander/SelfTest/FileOperations/`.
2. **Unify conflict rules & reduce parameter sprawl:**
   - Merge `ConflictArbiter`'s three interacting stores (`presetPolicy`, `policyGenerations[]` + `discardSourceComparison`, `decisionCache[]`) into a single ordered rule model with deterministic precedence (eliminating the root cause of `RS-RT-03`).
   - Replace `BuildConflictActionPolicy`'s 14 parameters with a typed context struct and review the `kMaxActions = 12u` fixed array (currently 12/12 full).
3. **Deduplicate shared helpers across host and cloud plugins:**
   - Extract `Common/PlugInterfaces/FileSystemWriterState.h` for writer poisoning / expected-replacement / expected-size logic across S3, GoogleDrive, MicrosoftDrive, and Curl.
   - Unify `KeepBoth` retry loops in `Plugins/FileSystem/FileSystem.FileOps.cpp` (`CopyItemImpl`, `MoveItemImpl`, `CopyDirectoryInternal`, `CopyDirectoryParallel`).
   - Extract `QuerySmbProtocolFlags` shared between `ReadSignedOnlineSmbInformation` and `ReadDeferredCopyDirectory` (also fixing missing `dfsShareFlags`).
   - Deduplicate S3 single-object publication lambdas in `FileSystemS3.S3.cpp` and document why both `aws-cpp-sdk-s3.lib` and `aws-cpp-sdk-s3-crt.lib` are linked in `Build/VcpkgLinkDependencies.props`.
4. **Replace brittle source-text-scraping tests (coordinate with [I4](Operation_Astrolabe_TestContractArchitectureMigration_2026-07-17.md)):**
   - Replace whitespace-stripped `.cpp` string assertions in `RedSalamander/SelfTest/Commands/Commands.Tests.PluginConfig.cpp:5600-5845` (which forced churn commits `59a13604e` and `85dac769a` and block splitting `State.cpp`) with behavioral runtime tests.
   - Split `RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.ItemResultReducer.cpp` (+5,184 lines in 5 days) by behavior.

---

## Authoritative specs expected to change

- `Specs/FileSystem/FileSystem_FileOperations.md`
- `Specs/FileSystem/FileSystem_S3.md`
- `Specs/FileSystem/FileSystem_MicrosoftDrive.md`
- `Specs/FileSystem/FileSystem_GoogleDrive.md`
- `Specs/FileSystem/FileSystem_FtpSftpScp.md`
- `Specs/FileSystem/FileSystem_Mtp.md`
- `Specs/Plugins/Plugins_VirtualFileSystem.md`
- `Specs/Plugins/Plugins_ViewerSqlite.md`
- `Specs/UI/UI_FileOperationsPopup.md`
- `Specs/Testing/Testing_SelfTests.md`

---

## Remediation ledger (2026-12-22, branch `ej/i70-redteam-fixes-20261221`)

Waves 0–2 implemented locally on `ej/i70-redteam-fixes-20261221` (rebased cleanly onto `origin/main` `4ad0db8c2` after PR #560 and PR #562 merged). Wave 3 remains open, so this plan stays in `Specs/Plans/WIP/`.

| ID | Status | Notes |
| --- | --- | --- |
| `RS-RT-01`–`RS-RT-04` | Implemented | Fixed popup callback lifetime, `wil::unique_hfile` at `CreateFileW` sites, `DiscardSameComparison` Apply-to-all clearing + user contextual priority over presets, and `FILESYSTEM_FLAG_CONTINUE_ON_ERROR` on upfront Recycle-unavailable routes. |
| `RS-RT-05` | Partially implemented (spec-aligned) | Added bounded 25 ms cancel-aware backoff (5×5 ms) and error-accurate localized note `IDS_FILEOPS_NOTE_DISCARD_SOURCE_RECYCLE_REFUSED` across all 5 `.rc` locales. Preserved the normative `Specs/FileSystem/FileSystem_FileOperations.md:2280-2288` per-item permanent-delete consent rule per STOP condition. |
| `RS-RT-06`–`RS-RT-11` | Implemented | Fixed late-cancel settlement on completed deferred collisions, `AdmitPaneTransfer` kind & `CopyOnly` Move disclosure guard, per-file `sourceRetained` tracking in `CopyDirectoryParallel`, fixed-drive generalization for `verifiedSmbDeleteSourceRoots`, `RetryCollectedCopyLockedSource` state + unsettled `remainingLocks`, mixed confirmation formatting, `DismissCompletedTask` `partialOutcome`, Change Attributes single-failure counting, H-27 `_camelCase` on `QualifiedItemPolicy`, `Common/LocalFileIdentity.h` header guards, and 10 localized diagnostic/note strings across all 5 locales. |
| `RS-RT-12`–`RS-RT-15` | Implemented | Fixed Microsoft Drive OAuth mutex/cv + cancellation, case-insensitive `MatchesGuardedSource`, Google Drive writer poisoning / `sizeKnown` / `E_OUTOFMEMORY` (with coordinator regression assertion for poisoned `Write`/`Commit` after rejected `SetExpectedReplacement`), and S3 conditional-write 404/3xx classification + zero-buffer streaming (`HandleReadStreamBuf::seekoff`). |
| `RS-RT-16` | Partially implemented | Fixed `if (progress.anyRemoved) progress.indeterminate = true;` when trailing `ListRecursiveObjects` fails. Reverted the subagent's `witnessAlreadyVerified = true` Pass-2 bypass after `RunDebugR0bResourceBudgetSelfTest` caught 2 failures (both versioned and unversioned same-ETag concurrent replacement checks rely on Pass 2); collapsing 2× `HeadObject` safely requires `ListObjectVersions` and is deferred to Wave 3. |
| `RS-RT-17`–`RS-RT-20` | Implemented | Fixed Microsoft Drive `{404, 422, 423, 507}` final-status handling + pre-dispatch auth error propagation, Local `ConfirmDirectCopyMetadataLoss` sharing-violation probe + `hadSkipped` precedence (coordinator fixed `openParent()` / `destinationParentPin` from `wil::unique_handle` to `wil::unique_hfile`), `ViewerSqlite` read-only authorizer / `SQLITE_LIMIT_ATTACHED=0` / `E_OUTOFMEMORY` / heap temp path, Curl/MTP/`LocalFileIdentity`/`FILESYSTEM_BIND_MOVE_SOURCE_CLEANUP`, and standardized `GetFileBasicInformation` ABI size handling (coordinator added `FileSystemDummy`, `FileSystemMicrosoftDrive`, and `FileSystemS3.IO.cpp` default initialization). |
| Wave 3 | Open | Structural decomposition, conflict-rule unification, shared helper extraction, S3 `ListObjectVersions` optimization, and source-scraping test migration remain pending. |

Verified locally (`x64 Debug`):
- `format.ps1 -Check`: passed (666 files).
- `build.ps1 -Platform x64 -Configuration Debug`: succeeded (**0 warnings, 0 errors**).
- `PluginContractTests.exe` (idle under `Z:\RedSalamander.Perf`): passed (`PCT_EXIT=0`; `FileSystem.dll`: 331/0, `FileSystem7z.dll`: 26/0, `FileSystemMicrosoftDrive.dll`: 324/0, `FileSystemGoogleDrive.dll`: 58/0, `FileSystemS3.dll`: 301/0, `FileSystemCurl.dll`: 267/0, `Terminal.dll`: 210/0, `FileSystemS3 multipart`: 50/0, `FileSystemS3 directory-transfer probes`: 237/0).
- `ViewerSqliteTests.exe`: 13/13 passed, 0 failed.
- `FileSystemCurlTests.exe`: passed (exit 0).
- `LocalizationTests.exe`: passed (exit 0).
- `validate.ps1`: passed (`Blocking findings: 0`).
- `Tools/Test-Changelog.ps1 -Base origin/main`: passed (6 pending fragments).

Remaining unexecuted gates: `SettingsSchemaTests.exe` / `CrashHandlingTests.exe` via `Tools\Run-AllTests.ps1` governed sandbox, interactive `FileOperations` / `Commands` suites, `x64 Release` and `ASanDebug`, `ARM64` builds, AppVerifier / strict handle checks (`RS-RT-02`), and live UNC SMB verification.

---

## Verification

- Before editing each wave, run `.\Test-Changes.ps1 -Explain` and targeted affected suites.
- Before pushing each remediation PR:
  - `pwsh -NoProfile -File .\validate.ps1`
  - `pwsh -NoProfile -File .\Tools\Test-Changelog.ps1 -Base origin/main`
  - `.\Test-Changes.ps1 -Mode PrePush`
  - Run x64 `Debug`, `Release`, and `ASanDebug` tests plus `ARM64` builds for touched native targets.
  - Execute `RS-RT-02` verification under Application Verifier / strict handle checks.
- Do not claim pending CI or unexecuted tests as passed.

## Done criteria

- All Wave 0 items (`RS-RT-01`–`RS-RT-06`) fixed and verified on `ej/i69-source-removal-continuation` before merging it to `main`.
- All Wave 1 (`RS-RT-07`–`RS-RT-11`) and Wave 2 (`RS-RT-12`–`RS-RT-20`) items fixed with regression tests and owning spec updates on `main`.
- Wave 3 items completed (or explicitly split to `I4`/`I62`/`I71` with accepting owners recorded).
- Move this plan to `Specs/Plans/Done/` with exact-path admission in `Test-RSProtectedDoneHistory` and remove its row from `Specs/Plans/WIP/README.md` only after all claimed in-scope items close.

## STOP conditions

- Stop and escalate for owner product decision if fixing `RS-RT-03`, `RS-RT-04`, or `RS-RT-05` changes user-visible conflict/consent choices beyond current `I69` `OD-1`–`OD-5` authority.
- Stop and re-check drift if `ej/i69-source-removal-continuation` or `origin/main` advances across the anchored line ranges before starting a wave.
- Never force-push `main`, never hand-edit `CHANGELOG.md`, and never delete/skip tests to achieve green status.
