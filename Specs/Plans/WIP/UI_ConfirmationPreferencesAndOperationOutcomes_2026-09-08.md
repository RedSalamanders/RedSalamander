# Confirmation preferences and accurate Copy/Move outcomes

Status: **ACTIVE, I18 — re-scoped 2026-12-06 into three tracks. T0 and T1 are executable; T2 waits for owner decisions A–D; T3 waits for I60 W4.2 and I62 Slice 5. Implementation not started.**

Priority: **P1** for T0 and T1; T2 and T3 follow their gates. Effort: T0 **S–M**, T1 **M–L**, T2 **L**, T3 **M**. Implementation risk: **High**, because suppressing a prompt or a loss decision must not weaken object identity, replacement authority or source retention.

Planned at: `3dcf7ab167211451882f2c50e202aec68a5a4318`, 2026-09-08. **Re-baselined at `4d7ab8f52`, 2026-12-06**, after 1,418 commits. The 2026-09-08 text remains in history: `git show 4d7ab8f52:Specs/Plans/WIP/UI_ConfirmationPreferencesAndOperationOutcomes_2026-09-08.md`. Appendix A maps its section and slice numbers, which frozen Done records still cite, to this revision.

Owner: this plan owns the Confirmation page, the confirmation-policy integration, the metadata policy and the typed metadata outcomes described here. Incoming ownership is listed in section 9. This is a **non-normative implementation proposal**: current contracts remain in force until the implementation, tests and authoritative-spec updates for a slice land together.

## 0. Re-baseline summary (2026-12-06)

Since the plan was written, I35, I63, I66, I67 and I68 delivered part of its scope and made owner decisions that contradict three of its rules. This revision:

- removes or converts to "reuse" what later plans delivered (section 4);
- records the five owner decisions that block the confirmation work (section 2);
- re-anchors every current-state claim at `4d7ab8f52` (section 3);
- splits the work into three tracks with independent gates:
  - **T0** characterization, executable now (section 5);
  - **T1** metadata outcomes and policy, executable now except T1.2, which waits for decision E (section 6);
  - **T2** confirmation policy and the Preferences page, gated (section 7);
  - **T3** Find, exit, User Menu and missing-path messages, gated (section 8);
- adds the obligations other plans routed here but this plan did not record (section 9);
- replaces the C0–C6 sequence (Appendix A maps it).

**What is still true.** No Confirmation page, confirmation settings, metadata policy, Copy sensitive-loss consent, hidden/system protection, non-empty-folder prompt, Find close/stop prompt, idle-exit prompt, User Menu review or missing-path creation prompt exists on main. The three concerns below still need to be kept apart.

## 1. Purpose, tracks and boundaries

Three concerns that a checkbox must not conflate:

1. **Operation confirmation**: the user reviews the operation, destination and applicable options before it starts.
2. **Mutation decisions**: an exact collision, protected item, changed object or dangerous consequence needs a decision when it becomes known. Confirming an operation does not authorize every later overwrite or loss.
3. **Result reporting**: whether content completed, which metadata was preserved, changed or lost, whether verification succeeded and whether the source remains. Hiding a message never changes those facts.

| Track | Scope | Status | Gate |
|---|---|---|---|
| **T0** | Characterize the current metadata producers, start routes and collision handling, including the hidden/system gap; record two authoritative-spec inaccuracies | Executable | None |
| **T1** | Typed per-feature metadata outcomes, Copy sensitive-loss consent, `requirePreservation`, the remaining result rows and the bridge/native parity test | Executable | T1.2 waits for decision E. Preferences edits coordinate with I60 W4.5 and I62 RS-SM-18 |
| **T2** | Confirmation page, start-confirmation policy by origin, overwrite/merge/protected/delete rows, the D-13 start control, archive extraction policy | Gated | Decisions A–D; I64 slice G for T2.3; I50 H5 before the delete rows |
| **T3** | Find close/stop, idle application close, User Menu review, missing-path creation on navigation | Gated | I60 W4.2 and I62 Slice 5 |

Retained boundaries:

- Permanent deletion, known security or data loss, uncertain identity and unresolved mutation outcomes are never silently accepted by a message preference.
- A complete Copy whose only shortfall is an allowed omission of ordinary metadata is never labelled **Partial** for that omission. This does not make a batch atomic or turn incomplete bytes, skipped files or failed verification into success.
- Deferred capabilities get a documented future default, not an inert live control or a persisted setting without a consumer.
- No plugin can suppress a host decision by choosing an origin. The host owns user-origin classification.

## 2. Owner decisions (open)

Only the owner can answer these. Each names what shipped since 2026-09-08 and this plan's recommendation. T2 does not start until A–D are recorded here with a date; T1.2 does not start until E is recorded.

| ID | Question | What shipped (verified at `4d7ab8f52`) | Recommendation | Blocks |
|---|---|---|---|---|
| **A** | Should routine Copy, Move, Paste, drag/drop and Delete ask before starting by default? | I66's accepted [target workflow](../Done/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md#target-workflow): F5, F6, Paste, drag/drop and a destination picker "start with the captured defaults"; ask only when the answer changes what happens; provider capabilities never create a new preference, success notice or confirmation. Routine Recycle never asks today (only Viewer Recycle and a mixed permanent selection do). | Keep I66 as the default. The Confirmation page adds the routine start rows (Copy, Move, Paste, drag/drop, Delete) as opt-in toggles, default **Off**; a Delete row set to On adds a new prompt rather than suppressing one. The protected-item and non-empty-folder rows default **On**: they ask only when the target is protected or non-empty, which fits I66's "ask when the answer changes what happens". Those prompts do not exist today, so the owner confirms them here too. | T2.1, T2.2 |
| **B** | Can a Recycle-to-permanent escalation cover more than one item? | I63 D-6: a direct **Delete all remaining permanently** button, no confirmation step. I68 D-4: when Recycle is known to be unavailable, one approval per task and source location. The original plan required exact-item escalation with no Apply to all. | Accept the delivered behavior. Delete preferences never govern escalation decisions, Delete source (13a) or RecycleUnavailable consent. | T2.3 |
| **C** | How does "overwrite without asking" work? | Automatic Replace already exists through the contextual rules (invariant 13b) and the preset (13c). Both run after typed refinement, on the same action policy, only when the item action is offered, and only for `RegularFileExists`. They are recorded as `ConflictDecisionOrigin::CachedScope` with one aggregate Issues row; no per-item receipt exists (I64 RB14 hands that question here). | Implement it as the task's initial preset on the 13b/13c arbiter path, with a distinct policy origin in Issues. Add per-item receipts only if T1.2's consent model needs them. Drop the separate receipt mechanism of the original §5.4. | T2.3, T1.2 (receipts) |
| **D** | Which preset values does the start surface offer, and what persists? | I63 D-13 built `OperationAdmission::presetCollisionPolicy` (Ask, Skip, Replace older, Keep both) "as recommended, not confirmed one by one"; I64 RX1 asks for confirmation. No production code sets it. | Confirm D-13. Persist one enum default (proposed `fileOperations.defaultCollisionPolicy`: `ask`, `skip`, `replaceOlder`, `keepBoth`, `replace`, default `ask`) instead of the boolean `fileOverwrite`. `replace` is a new preset value; the engine has no unconditional Replace preset today. Show it on the Confirmation page as "If a file already exists" and let the start surface override it for one task. | T2.1–T2.3 |
| **E** | Must Copy ask before losing Mark of the Web, named streams or extended attributes? | Spec ([Verification and metadata](../../FileSystem/FileSystem_FileOperations.md#verification-and-metadata)): Copy publishes and records a Warning per object. Managed Move already asks on the identity-owned stage before publication (Move anyway, Copy and keep source, Skip item). I66 routes any change to which losses require consent here. | Ask on Copy too, by reusing the Move stage gate with Copy wording (Copy anyway, Skip item, Cancel). Keep the direct-final route where loss is ruled out before writing. | T1.2 |

Record each answer here as `Decision X (owner, yyyy-mm-dd): ...` before the dependent slice starts.

## 3. Current state at the re-baseline

Anchors are at `4d7ab8f52`. Prefer the named symbol; lines drift. "Verified" means read in code or spec; "inferred" is marked.

### 3.1 Start and ingress

| Fact | Where | Consequence |
|---|---|---|
| The specs still say routine accepted-default Copy/Move does not invoke a generic confirmation. | `FileSystem_FileOperations.md` ingress table and routine-start rules (about line 526); `UI_FileOperationsPopup.md` (about line 527) | T2 changes product policy only if decision A says so. |
| `transferConfirmationRequired` no longer exists. `FileOperationState::StartOperation` takes `admission.requireConfirmation`, counts Copy-only plans, and has two branches: without the flag, a Copy-only Move gets its own question with Cancel as default; with it, `ConfirmNonRevertableFileOperation` shows the options plus the Copy-only notice. | `FolderWindow.FileOperations.State.Runtime.cpp` | The policy resolver replaces the boolean and keeps the Copy-only Cancel default. |
| Who sets `requireConfirmation`: F5/F6 pass `withOptions`; Paste, drop and the Move folder picker pass `false`; Find passes `false`; Compare sets it for Move only; Viewer Delete passes `true`. | `FolderWindow.FileOperations.cpp` (`StartFileOperationFromFolderView` and command handlers), `FindFilesWindow.cpp` | Each ingress row in section 7.5 maps to one of these call sites. |
| Shift+F5/Shift+F6 still open With Options; command IDs are stable. | `ShortcutDefaults.cpp`, `CommandRegistry.cpp`, `RedSalamander.cpp` | No ID or binding changes. |
| `FileOperationRequest::Origin` is reduced to a delete-only origin and never reaches transfer admission. | `FolderView.h`, `FolderWindow.FileOperations.cpp` | T2.2 carries the origin into `OperationConstruction`. |
| There is no right-drag Copy/Move menu; drop effects use Ctrl and Shift only. | `FolderView.DragDrop.cpp` | The original right-drag row is removed. |
| `OperationOptions` holds link policy, verify, execution mode and bandwidth. A value-only `OperationConstruction` sits beside `OperationAdmission`, which carries `presetCollisionPolicy` (seeded into the task by `SeedPresetCollisionPolicy`). No metadata policy exists. | `FolderWindow.FileOperationsInternal.h`, `FolderWindow.FileOperations.State.Conflict.cpp` | T1.3 adds the metadata policy; T2 uses the admission as the start-surface hook. |
| The prompt ABI `HostFileOperationPromptOptions` has no collision or metadata field; it has reserved space. | `Common/PlugInterfaces/Host.h` | Extend in source-tree lockstep only if a plugin-hosted surface needs it. |

### 3.2 Collisions, protected items and merge

| Fact | Where | Consequence |
|---|---|---|
| Actions: Replace (Overwrite), Replace read-only, Replace link, Keep both (automatic sibling name), Skip, Retry, Cancel, Delete source (13a) and the Recycle escalation actions. There is no user-named Rename action. | `FolderWindow.FileOperationsInternal.h`; spec collision action table | Prompts and help use these names. |
| Bulk handling: one task-scoped Apply to all cache keyed by the typed scope (64 slots); contextual rules (13b: Replace older/newer/smaller/larger, Skip same size and date, Delete source rules); preset (13c). Rules evaluate before the checkbox cache; disagreeing grants force a visible decision. | spec invariants 13a–13c; `FolderWindow.FileOperations.State.cpp` | Section 7.5's precedence ladder includes them. |
| Replacement authority: bound object identity, else the expected occupant plus one replacing rename (`IFileSystemExpectedOccupantPublication`, `IFileWriterExpectedReplacement`); a changed occupant returns `ERROR_REVISION_MISMATCH` and asks again. I63 D-4's third level ("as Explorer") is not in the authoritative spec; Local states no fallback to writing over the occupant. | spec replacement rules | Where neither level is available, the reduced safe action set of section 7.6 still applies. |
| Spec wording conflict: invariant 3 accepts "a decision or a policy the user chose"; the receipt paragraph near the collision table still requires "a typed user decision". | `FileSystem_FileOperations.md` [Product invariants](../../FileSystem/FileSystem_FileOperations.md#product-invariants) and the legacy-flags paragraph | T0.6 records it; T2.3 fixes the receipt paragraph. |
| Only `FILE_ATTRIBUTE_READONLY` creates a protected class (`ReadOnlyRegularFileExists`). Nothing in the collision state reads `FILE_ATTRIBUTE_HIDDEN` or `FILE_ATTRIBUTE_SYSTEM`. The 13b rules apply to "regular writable collisions" and exclude read-only. | `FolderWindow.FileOperations.State.cpp` (verified: no hidden/system reference); spec 13b | Inferred: a Replace rule, preset or Apply to all can replace a hidden or system file without disclosing it. T0.3 characterizes this. |
| A folder onto an existing folder merges with no decision, including at identity-less locations (I63 B1.5). No `directoryMerge` concept exists. | spec invariant 7; I63 B1.5 | `directoryMerge` default Off matches today. |

### 3.3 Delete and archives

| Fact | Where | Consequence |
|---|---|---|
| Permanent Delete pins the selected roots, then asks on the task card. | spec [Delete and Recycle](../../FileSystem/FileSystem_FileOperations.md#delete-and-recycle); `StartOperation` | Unchanged. |
| Routine Recycle has no confirmation (pane, FolderView request path, Find). Viewer Recycle and a mixed permanent selection ask. `UI_FolderView.md` still says Delete runs "with confirmation". | `FolderWindow.FileOperations.cpp`, `FindFilesWindow.cpp`, `docs/FileOperations.md` | The FolderView wording is stale (T0.6). |
| I68: explicit SMB Recycle signals; RecycleUnavailable approval per task and source location; by-name delete keeps expected facts and selected membership. I63 D-6: Delete all remaining permanently. #506 and #508: Delete source for verified C-to-SMB moves and same-size repeats. | I68, I63, spec 13a | Decision B. |
| No non-empty-folder delete confirmation exists. The Shell Recycle handoff still passes selected roots without host enumeration (`DeleteToRecycleBinCore`). | `Plugins/FileSystem/FileSystem.FileOps.cpp` | Section 7.7's root-scope disclosure stays valid. |
| Mounted 7z is read-only. Unpack Replace is a job policy (Skip or Replace) committed per target through `CommitGuardedUserFile` (I67 RS-05); Unpack does not use the transfer collision engine. Copy out of a mounted archive does. Pack delete-after consent, the read-only stop and the 4,096-binding limit are I67 RS-09 behavior. | `FolderWindow.FileSystem.Commands.cpp`; `UI_CommandMenuKeyboard.md` | T2.3 maps the default collision policy onto the Unpack job policy or routes Unpack through the arbiter. |

### 3.4 Metadata and results

| Fact | Where | Consequence |
|---|---|---|
| `FileSystemItemMutationResult` is V3: lost, changed and informational masks plus the first failure. No outcome enum, requirement or provenance field exists. Feature masks and the per-class transfer result exist. | `Common/PlugInterfaces/FileSystem.h` | T1.1 extends it in source-tree lockstep. |
| Local direct-final Copy (`CopyFileWithRetainedFinalObject`) and the staged route both report V3. EFS loss fails closed. Loss of MOTW, named streams, EA or attributes publishes with `S_OK` and a Warning. | `Plugins/FileSystem/FileSystem.FileOps.cpp`; spec metadata table | Decision E; T1.2. |
| Managed Move asks on the identity-owned stage before publication; a late loss keeps the source and emits `FileOps.Metadata.LateMoveSourceRetained`. | spec [Verification and metadata](../../FileSystem/FileSystem_FileOperations.md#verification-and-metadata) | T1.2 reuses this gate for Copy. |
| Only Local produces typed metadata outcomes (native V3, or as the only `IFileSystemBoundMetadata` implementer for the bridge). S3, Curl, cloud providers, MTP and 7z produce none. | `FolderWindow.FileOperations.State.cpp` (inferred for the non-Local routes) | T1.1 records them as unassessed, never preserved. |
| Results: **Completed with warnings** and the Warnings chip exist; severities are Debug, Info, Warning and Error; categories follow `metadata.<feature>.<outcome>`; `autoDismissSuccess` does not dismiss a task with warnings, errors or a partial result; Partial is used only for skips or `ERROR_PARTIAL_COPY`. No "required metadata not preserved" state exists. | `UI_FileOperationsPopup.md`; `FolderWindow.FileOperations.State.Runtime.cpp` | Section 6.5 keeps only the strict-mode and accepted-loss rows. |

### 3.5 Settings, Preferences and other surfaces

| Fact | Where | Consequence |
|---|---|---|
| No confirmation, overwrite, merge, metadata or delete-confirmation setting exists. `FileOperationsSettings` holds popup and display flags (including `showInformationalNotes` and `mirrorDecisionsInPane`), verify, `copyLinkPolicy`, parallel, bridge and bandwidth limits, diagnostics and Issues-pane state. | `Common/SettingsStore.h`; `Specs/SettingsStore.schema.json` | New keys only. |
| `schemaVersion` is 16 with no migration; a version bump backs up and discards existing profiles. Missing keys use defaults; a known field with the wrong type logs and keeps its default; the writer omits defaults; unknown top-level keys are preserved. Section-level recovery exists only for `fileActions`, `userMenu` and `shortcuts`. External reloads treat listed sections as disk-authoritative. | [Core_Settings.md](../../Core/Core_Settings.md); `Common/Common/SettingsStore.cpp` | Section 7.4: no version bump, field-level fallback, join the reload list. |
| Preferences has 13 categories with a separate visible order. Each page defines its own toggle card (for example `FileOperationsToggleCardDx`). Dirty state (`IsDirty`) and the save merge (`SaveSettingsFromDialog` → `MergePreferencesOwnedFileOperationsSettings`) are explicit projections. No Preferences-wide search index exists. DxUi API 6 (H5) changed failure and lifecycle handling, not the Preferences control API. | `Preferences.Internal.h`, `Preferences.Dialog.cpp`, `Preferences.Internal.cpp`, `Preferences.FileOperations.cpp`; [UI_PreferencesDialog.md](../../UI/UI_PreferencesDialog.md) | Section 7.3 drops the search-index requirement. |
| Change Attributes still disables Compressed and Encrypted. | `FolderWindow.FileSystem.Commands.cpp` | Compress/encrypt rows stay deferred. |
| `FindFilesWindow::OnClose` sets `_closeRequested`, persists state, cancels the session, hides and defers teardown; there is no close or stop prompt. | `FindFilesWindow.cpp` | T3.1 evaluates its policy before these transitions. |
| `OnMainWindowClose` calls `ConfirmCancelAllFileOperations` when work is active and returns immediately when idle. Self-test modes reach it only through `OwnedShutdownSelfTest`. | `RedSalamander.cpp`, `FolderWindow.FileOperations.cpp` | T3.1 tests use that hook. |
| User Menu: `CommandUserMenu` builds the plan with `FileActionLauncher::BuildExternalLaunchPlan` and launches with `LaunchExternalPlan`; there is no review. | `FolderWindow.Viewers.cpp`, `FileActionLauncher.cpp` | T3.2 inserts the review between building and launching. |
| A missing navigation path shows `IDS_FMT_INVALID_PATH`. The transfer options prompt has no editable destination. | `NavigationView.Edit.cpp`, `NavigationView.FullPathPopup.cpp`, `FileOperationConfirmation.cpp` | `createMissingPath` applies to navigation only (T3.3). |

## 4. Delivered elsewhere: reuse, do not rebuild

| Delivered | By | Consequence here |
|---|---|---|
| Native Copy routes report lost/changed/informational masks to the host; the host classifies them like the bridge. | [I35](../Done/FileOperations_CopyMoveUxAndReliabilityReview_2026-10-11.md) S1b | T1.1 generalizes this channel; it is not a new one. |
| Severity taxonomy; ACL, owner and group inheritance as one Information note per task; unsupported timestamps/permissions as one note; route-neutral `metadata.<feature>.<outcome>`. | I35 R5.4, R5.5 | Section 6.3 states it as current behavior. |
| **Completed with warnings** caption and Warnings chip; `autoDismissSuccess` keeps warnings visible (D-5.3). | I35 R5.7, R9.8 | Section 6.5 drops the "add Completed with warnings" work. |
| `showInformationalNotes` and `mirrorDecisionsInPane` on the File Operations page. | I35 R5.3, R8.11 | T2.1 relocates the `mirrorDecisionsInPane` control to "Show message"; the persisted key stays `fileOperations.mirrorDecisionsInPane`. |
| Preset collision engine (`presetCollisionPolicy`). | [I63](../Done/FileOperations_UxFidelityAndPaneActivation_2026-11-10.md) B6, D-13 | Decision D. |
| Identity-less merge and replacement (expected occupant plus atomic rename). | I63 B1.5, B2, D-4 | Sections 7.5–7.6. |
| Contextual collision rules; repeated Delete source for same-size-and-date pairs; practical Permanent Delete and RecycleUnavailable approval. | [I68](../Done/FileOperations_CollisionPoliciesAndPracticalDelete_2026-12-02.md) D-2–D-5; I63 D-5, D-6; #506, #508 | Decisions B and C; section 7.7. |
| Copy-only Move question before queueing; one Apply to all control; combined read-only/cleanup decision; staged pre-publication metadata consent for managed Move; `copyLinkPolicy` default; asynchronous Create Directory and Pack/Unpack with delete-after consent in their own surfaces. | [I66](../Done/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md) | T1.2 reuses the Move gate; section 7.5 treats these surfaces as owning dialogs. |
| Mutation ingress baseline inventory at `ac619f860`. | I66 [baseline inventories](../Done/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md#2-baseline-reference-inventories) | T0.4 refreshes it instead of re-enumerating every route. |
| Unpack Replace as a guarded job policy; Pack originals-kept warning. | [I67](EcosystemAuditRemediation_2026-12-01.md) RS-05, RS-09 | T2.3 builds on `cmd_guarded_output_and_unpack_policy_contracts`. |

## 5. Track T0 — characterization (executable)

Capture current behavior as evidence before any policy change. Record expected current behavior as a baseline without relabelling a defect as a pass. Use runtime boundaries, not source-shape assertions ([I4](Operation_Astrolabe_TestContractArchitectureMigration_2026-07-17.md)).

- [ ] **T0.1 Metadata producers.** For each Copy and managed Move route (Local direct-final, Local staged, bridge, S3, Curl, Google Drive, Microsoft Drive, MTP, copy out of 7z, Unpack), record which features are reported, through which channel, and what a missing report means today. List routes that report nothing.
- [ ] **T0.2 Sensitive loss today.** Local fixtures that lose MOTW, a named stream and an EA on Copy (expected: published, Warning per object) and on managed Move (expected: stage consent; late loss keeps the source). Record which items took direct-final and which staging.
- [ ] **T0.3 Hidden/system collisions.** Replace a hidden, a system and a hidden+read-only destination through a single Replace, Apply to all, a 13b Replace rule and the 13c preset (self-test seeded). Record whether any prompt or Issues row discloses the attribute.
- [ ] **T0.4 Start routes.** Refresh I66's ingress inventory for the rows changed since `ac619f860`: F5/F6, Shift+F5/F6, Paste, drop, Move folder picker, Find transfer, Compare sync, Viewer Delete, pane Delete, Find Delete, Unpack. Record `requireConfirmation`, the surface shown and the prompt count, and whether Recycle of a read-only item asks.
- [ ] **T0.5 Space decisions.** Record that `InsufficientSpace` and `SpaceUnknown` have policy rows but no producer ([UI_FileOperationsPopup.md](../../UI/UI_FileOperationsPopup.md)); T2.2 owns the producer (I35 R8.2).
- [ ] **T0.6 Authoritative inaccuracies.** Route two corrections to their spec owners in a separate small change, with consistency-ledger review: `UI_FolderView.md` says Delete runs "with confirmation"; the `FileSystem_FileOperations.md` receipt paragraph says "typed user decision" where invariant 3 accepts a chosen policy.

Verify: the new characterization cases pass and record current behavior; `.\Tools\Get-SpecInventory.ps1 -FailOnFindings -NoReports` exits 0. Proposed families: FileOps `ConfirmationMetadata` (T0.1–T0.2), FileOps `ConfirmationPolicy` (T0.3), Commands `cmd_confirmation_ingress_` (T0.4).

## 6. Track T1 — metadata outcomes and policy (executable)

### 6.1 What this fixes and what it cannot promise

"Some attributes cannot be copied" does not mean a file's bytes were partially copied. Suppressing a warning cannot prove that required metadata or content succeeded.

Keep the existing publication, verification, source disposition, cancellation and indeterminate axes. Add typed per-item metadata information: feature, requested treatment, capability (supported, unsupported, unknown), outcome (preserved, changed, omitted, failed, unassessed), reason or error, and any accepted risk scope. Derive the UI aggregate from these facts, never from whether a dialog appeared or from `HRESULT` alone.

This plan does **not** promise all-or-nothing recursive Copy. A later access failure, changed file, cancellation, exhausted space or denied risk can leave earlier complete files at the destination; that aggregate remains partial or incomplete. I63 D-15 deferred undo to a separate plan that consumes these per-item results.

### 6.2 Metadata policy

Add `fileOperations.metadataPolicy` (`compatible`, default; `requirePreservation`) on the existing **File Operations** page. It defines the requested preservation, not message frequency. The Copy/Move options surface may override it for one Copy or managed Move. Native Move shows it as not applicable.

| Policy | Ordinary metadata | Sensitive metadata | Copy and Move consequence |
|---|---|---|---|
| **Compatible** | Attempt supported ordinary attributes and timestamps; permit documented unsupported features, precision and inheritance differences; record exact omissions. An unexpected failure is a Warning, not a claim of preservation. | No standing authorization to lose named streams, EA, MOTW or EFS protection, or to weaken security unexpectedly. | Complete content with only allowed ordinary omissions is **Completed with warnings**, never Partial for those omissions. Ordinary warnings alone do not block qualified managed-Move cleanup. |
| **Require preservation** | Every applicable requested ordinary feature must be preserved within the provider's documented semantics. Known lack of support refuses or skips the item before content where possible. Unknown support is checked on workers, never assumed. | Same stronger rules; this policy never authorizes decryption or claims an ACL/owner clone. | An unmet requirement is **Needs attention — required metadata not preserved**; a managed Move keeps its source. A complete published file is still reported complete and published, with the failed requirement separate. No recopy or deletion to simplify the status. |

"Require preservation" is a bounded transfer requirement, not a backup mode. A feature is never classified absent because a provider could not assess it: mark it unassessed and enforce the chosen requirement. Never compare serialized local attribute bitfields as if they meant the same thing on every provider.

When a late ordinary metadata failure is found after publication, show it in result details. Never ask a "Continue copying?" question that could replay a committed mutation. Compatible records a Warning; Require preservation records an unmet requirement. Expected timestamp precision differences are Information.

### 6.3 Feature treatment

| Feature | Treatment |
|---|---|
| Default data stream | Always the complete logical content. A short write is a content failure, not permitted metadata loss. Verification stays an independent result. |
| Ordinary attributes and timestamps | Best effort under Compatible; required within documented precision under Require preservation. A transient failure is distinct from known unsupported capability. Do not transfer staging-only Hidden or Temporary state as user metadata. |
| Directory metadata | Restore supported timestamps deepest-first for created directories. Do not overwrite a pre-existing merge destination's attributes or timestamps. |
| NTFS compression | Destination inherits its parent on Copy and managed Move; native same-volume Move keeps the object. Never a note or a loss (current behavior). |
| ACL and owner | Destination inheritance (current behavior): inheritance differences are one Information note per task; a protected source DACL replaced by inheritance, or an unreadable descriptor, is a Warning. Exact cloning is out of scope; strict mode never claims a security clone. |
| Named streams and EA | They may contain data. Today Copy publishes with a Warning per object and managed Move asks on the stage. After decision E, Copy asks before publication as well. |
| MOTW | Security-significant. Same as named streams; combine with the stream that carries it, never prompt twice. Message preferences are never acceptance. |
| EFS | Never silently decrypt. Local direct-final Copy fails closed; this plan adds no plaintext output. Existing consent and source-retention rules for other routes remain. |
| Sparse allocation | Preserve where supported. Logical inflation is a space decision before writing; an ordinary-metadata setting cannot approve it. |
| Placeholders | Recall only through the existing hydration gate. Preserve the BR-4 parallel-worker regression. |
| Links | Copy Preserve/Skip and literal Move semantics are unchanged. A link is not an ordinary metadata bit. |
| Remote and archive metadata | Use advertised and observed support. A read-only destination is an unsupported operation, not "copy while ignoring options". Unreported metadata is unassessed. |

### 6.4 Publication and provider integration

- Extend the V3 result in source-tree lockstep with the outcome typing of section 6.1. Check `sizeBytes`, versions and enums at every ABI boundary and update every producer and consumer. A missing report is never "preserved".
- Known sensitive loss is resolved before final publication. Where it can only be learned while applying metadata, use the existing identity-owned stage and decide there (the managed-Move gate). Direct-final Copy is eligible only when the accepted policy cannot need a pre-publication decision; **unknown is not proof of eligibility**. Keep and measure direct-final for proven-compatible items.
- For a published file whose final metadata application fails, never replay Copy or delete and recreate it. Under Require preservation a managed Move keeps its source; under Compatible, ordinary warnings alone permit qualified cleanup. Known sensitive loss still needs its explicit decision before cleanup. Indeterminate publication or cleanup never becomes success.
- I64 RB14: a bulk policy reads each item's facts but creates no receipt. Decide in T1.2 whether Copy consent needs item-scoped receipts. If it does, they belong to this consent model and RB14 moves here.

### 6.5 Remaining result rows

Already delivered and unchanged: Completed; Completed with warnings for allowed ordinary loss; Partial for skips; verification failure or unavailability; Copied, source kept; Indeterminate and Retained incomplete. Still to add:

| Scenario | Presentation |
|---|---|
| Unsupported ordinary feature under Require preservation | **Needs attention — required metadata not preserved**; content and publication state stay exact; a managed-Move source is kept. |
| Named-stream or MOTW loss accepted under decision E | **Completed with warnings — named stream not copied**, recording the accepted scope. The loss stays in details. |
| Route that reports no metadata | Information "metadata not assessed" once per task, never "preserved". |

Derive any new aggregate from typed axes; do not change existing numeric or public enum meanings. Deduplicate warnings by item and feature. Attention states are never auto-dismissed. The separate "also dismiss canceled" option (I35 R9.8) remains optional and outside this plan.

### 6.6 T1 checklist

- [ ] **T1.1 Typed outcomes.** Extend the V3 channel with requested treatment, capability and outcome; mark non-reporting routes unassessed; add the bridge/native route-parity self-test that I35 R5.5 sequenced after this work.
- [ ] **T1.2 Copy sensitive-loss consent** (after decision E). Reuse the managed-Move stage gate for Copy; prove direct-final eligibility per item; resolve RB14.
- [ ] **T1.3 Require preservation.** Add `fileOperations.metadataPolicy` (settings, schema, File Operations page, options override) and its enforcement and results.
- [ ] **T1.4 Results.** Add the rows of section 6.5 to the popup and Issues; keep complete bytes, warnings, required failures, skips, verification and source retention distinct.

Verify: FileOps `ConfirmationMetadata` cases pass with byte checks and exact publication/source assertions on the owned Perf root, including the alternate volume; performance evidence shows which items used direct-final and which used staging; Settings and Preferences cases for the new key pass.

## 7. Track T2 — confirmation policy and Preferences page (gated)

Starts only after decisions A–D are recorded. T2.3 also waits for I64 slice G, and the delete rows wait for I50 H5 (section 9).

### 7.1 Page

Add **Preferences > Confirmation** immediately after File Operations, with two sections, **Confirm on** and **Show message**, and explanatory notes for the conditions of section 7.2.3. Rows that depend on T3 appear only when T3 lands.

### 7.2 Rows and defaults

"On" means show the confirmation or message when applicable. "Always" is a required decision shown as text, not a toggle. Every default below follows decision A's recommendation and is confirmed or changed when decision A is recorded. The **Today** column says whether the default keeps current behavior or adds a prompt.

#### 7.2.1 Confirm on

| Row | Default | Today | Meaning |
|---|---|---|---|
| **Copy operations (menu and keyboard)** | Off | Same | F5 and command-based Copy show the options surface before starting. |
| **Move operations (menu and keyboard)** | Off | Same | F6 and command-based Move. A known Copy-only route always asks (current behavior). |
| **Paste files** | Off | Same | Every file-paste entry point. Text paste is unaffected. When On, show the captured clipboard operation and destination before consuming a cut list. |
| **Drag-and-drop transfers** | Off | Same | Internal and inbound drops handled by the app, including modifier-resolved Copy/Move. |
| **Delete files and directories** | Off | Same | On adds a Recycle confirmation; today none exists for pane, FolderView or Find Delete. |
| Permanent deletion | Always | Same | Shift+Delete, non-recyclable deletion and archive cleanup consent. Escalations follow decision B. |
| **Delete non-empty directories** | On | Adds a prompt | Asks even when routine Delete is Off. Covers the disclosed contents of the selected folder. |
| **If a file already exists** | Ask | Same | Decision D: Ask, Skip, Replace older, Keep both or Replace. Replace means automatic replacement of an ordinary regular file after exact qualification (section 7.6). Help: "Protected files still follow their own settings." No archive exemption. |
| **Delete hidden or system files** / **directories** | On | Adds a prompt | Uses the object's no-follow attributes, including descendants discovered later. |
| **Overwrite hidden or system files** | On | Adds a prompt | Needs a new hidden/system collision class (T0.3). Applies to rules, presets and Apply to all, not only single prompts. |
| **Delete read-only files** | On | Partly: Permanent Delete asks when the provider reports a read-only blocker | Clearing read-only is a disclosed consequence. Off cannot authorize an unqualified mutation. T0.4 records the Recycle case. |
| **Overwrite read-only files** | On | Same | Uses the existing `ReadOnlyRegularFileExists` class and **Replace read-only**. Combines with hidden/system into one prompt. |
| **Merge directories** | Off | Same | Off keeps today's silent merge, including identity-less merges (I63 B1.5). On asks once for the selected merge subtree; child collisions keep their own rules. A folder on a file is never a merge. |
| **Review User Menu commands before running** | On | Adds a prompt | Ships with T3.2. |
| Compress/uncompress, encrypt/decrypt | Deferred, On when supported | Not available | Change Attributes disables them today. Copy compression inheritance never uses these rows. |
| Change Attributes | Covered by its dialog | Same | No new row. |

#### 7.2.2 Show message

| Row | Default | Meaning |
|---|---|---|
| **Some selected attributes or options cannot be preserved** (`metadataCompatibility`) | On | Explains known ordinary omissions before the affected change, coalesced into an existing prompt when the facts are already known. Off follows the captured metadata policy with result details and no advisory. Never converts Require preservation into Compatible. Needs T1. |
| **Mirror decisions in the pane** | On | Relocated from File Operations (I35 R8.11); the persisted key stays `fileOperations.mirrorDecisionsInPane`. |
| **Close Find results**, **Stop an active search**, **Close RedSalamander**, **Create a missing folder when navigating** | See section 8 | Ship with T3. |
| Close an archive with edited files; Update an existing archive; Always on Top | Deferred | No edit/write-back lifecycle, archive update or general Always on Top command exists. |
| Compare one/two-hour differences; Email selected files | Excluded | No such feature or command. |

#### 7.2.3 Conditions no preference suppresses

Explain these beneath the two sections:

- Permanent deletion; escalations follow decision B and remain typed decisions.
- Exact destination link or type mismatch, same-object or self-descendant conflicts, missing identity or authority, and changed objects.
- Known EFS plaintext exposure, loss of MOTW, named streams or EA, unexpected security weakening and required verification failures.
- Sparse inflation, hydration, insufficient or unknown space, overlap/interlock and owned-artifact decisions.
- Unknown commit outcomes and retained incomplete content.
- Unsaved edits and settings, and pending work at exit. An accepted owning dialog covers the same decision once.

### 7.3 Page design

- Category **Confirmation**, inserted after File Operations in both the category enum and the visible order of [UI_PreferencesDialog.md](../../UI/UI_PreferencesDialog.md).
- Follow the File Operations page's own DxUi toggle-card pattern; there is no shared toggle card to reuse.
- Every live row is a labelled toggle (or, for "If a file already exists", a choice control) with help that says what Off does. Notes expose text, not TogglePattern.
- Keyboard (Tab, Shift+Tab, Space), pointer, UIA TogglePattern, stable automation IDs, accessible names and help, high contrast, RTL and 100/150/200% DPI.
- Preferences has no search index. This plan does not build one.
- Restoring defaults updates only the draft. Changes never affect a running task.
- Every new string is translated in the four shipped satellites (cs-CZ, fr-FR, ja-JP, sk-SK) before the production cut (I60 D-10).

### 7.4 Settings contract

Add the optional `confirmations` section within `schemaVersion` 16 (no version bump). Each key ships only with the slice that consumes it. The values below are the defaults, shown for reference; the writer omits them:

```json
{
  "confirmations": {
    "confirmOn": {
      "copy": false,
      "move": false,
      "paste": false,
      "dragDrop": false,
      "delete": false,
      "nonEmptyDirectoryDelete": true,
      "hiddenSystemFileDelete": true,
      "hiddenSystemDirectoryDelete": true,
      "hiddenSystemFileOverwrite": true,
      "readOnlyFileDelete": true,
      "readOnlyFileOverwrite": true,
      "directoryMerge": false
    },
    "showMessage": {
      "metadataCompatibility": true
    }
  }
}
```

The collision default lives in `fileOperations.defaultCollisionPolicy` (decision D); the metadata policy in `fileOperations.metadataPolicy` (T1.3). T3 adds `confirmOn.userMenuCommand` and `showMessage.closeFindResults`, `stopSearch`, `closeApplication` and `createMissingPath`. There is no `permanentDelete=false`, no global safety switch and no persisted "Move anyway" grant.

- Follow [Core_Settings.md](../../Core/Core_Settings.md) and the shared app-settings contract: missing members use defaults; a known member with the wrong type or an invalid enum logs a diagnostic and keeps its default, never coerced to "do not ask"; the writer omits defaults; an explicit value equal to the default is not written; unknown top-level keys survive.
- Add `confirmations` to the disk-authoritative external-reload list.
- Path: model → parse/write/validate → schema → `workingSettings` → `IsDirty` projection → save-merge projection → Apply/OK → runtime notification. Control callbacks change only `workingSettings` and call `SetDirty` on the root dialog; Cancel discards; a failed Apply stays dirty.
- Extend the settings field-case table in `Commands.Tests.Settings.cpp`.
- With decision A's recommended defaults, existing installations keep today's behavior. If the owner chooses On defaults, existing installations change behavior; say so in release notes.

### 7.5 Policy resolution

One small typed resolver beside the existing File Operations plan/issue policy, not a second prompt manager. Inputs: operation kind and **origin** (carried into `OperationConstruction`); the captured settings, collision default and metadata policy with an in-memory settings revision; the immutable selection, endpoints and options; the coverage of an already accepted owning dialog; exact per-item facts only when existing workers discover them. Output: **Show start options**, **Covered by owning dialog**, **Use captured defaults** or **Needs material decision** with a finite reason set. It is never a boolean permission to mutate.

| Origin | Ordinary start row | Owning-dialog rule |
|---|---|---|
| F5/F6, menus, destination picker | `copy` / `move` | A picker covers the decision only if its final action shows the summary and applicable options. |
| Shift+F5/Shift+F6, With Options | Always shows | Never suppressed. |
| Paste | `paste` | Copy-only and risk rules still apply. |
| Internal or inbound drop | `dragDrop` | Ctrl/Shift resolve the action; there is no right-drag menu. |
| Find transfer | `copy` / `move` | Extend Find's own summary; never stack a pane dialog. |
| Compare sync | `copy` / `move` | The manifest summary is the confirmation when equivalent; never regenerate from the pane selection. |
| F2, Batch Rename, Change Case | Editor commit / preview Run (I60 D-07) / options | No generic Copy/Move confirmation; collisions use the same policy. |
| Change Attributes | Its dialog | Acceptance covers values and recursive scope; depends on I60 W4.3's off-UI-thread prompt marshaling. |
| Pack / Unpack | Archive options dialog | Section 7.7. |
| User Menu | `userMenuCommand` | T3.2. |

Item decision precedence: hard validity → mandatory risk decisions → protected-item settings (hidden/system/read-only) → task policies (13b rules, 13c preset including the collision default) → the Apply to all cache → the ordinary row. Agreeing rules apply once; disagreement forces a visible decision (current 13b behavior). Unknown attributes never qualify a file for automatic replacement.

Timing: routine confirmation happens before task publication and clipboard consumption; render cheap known facts and label unknown counts as unknown; never enumerate a tree to fill the dialog. Selection, endpoints, options and policy are immutable after acceptance. Cancel publishes no task, performs no mutation and consumes no cut list; a clipboard sequence change refuses stale acceptance. Permanent Delete and item-dependent questions stay on the task card before the affected mutation. Combine reasons known at the same boundary into one prompt. One actionable prompt per task through the existing arbiter. A task holds its transfer slot while a prompt waits (I60 D-11). Closing the popup is hide, not consent; closing a synchronous start confirmation is Cancel.

### 7.6 Automatic replacement

- Collision default **Replace** applies only to a qualified ordinary regular-file conflict whose stronger protections are Off or inapplicable. It runs on the 13b/13c arbiter path after typed refinement, so it keeps the same exact replacement authority as a visible decision, and Issues names it as a Preferences policy, distinct from `CachedScope`.
- Where the route has neither bound identity nor an expected-occupant replacement, show the reduced safe action set (Skip, Keep both where supported, Cancel). The policy never adds Replace to a route that cannot qualify it.
- A changed destination needs fresh refinement; a newly protected, type-changed or link destination goes through its stricter policy. Retry stays proof-gated.
- `directoryMerge` On asks once per selected merge subtree and eligible merge class without granting child replacement.
- `delete` Off suppresses only a routine Recycle confirmation. Non-empty and protected reasons may still ask. A failed Recycle never falls through to permanent deletion without its typed decision (decision B scope).

### 7.7 Delete and archives

- Selected roots combine known reasons in the initial Recycle or Permanent Delete card. Host-walked recursive work discovers non-empty and protected conditions on workers before mutating that subtree; non-emptiness uses first-child discovery, and unknown never auto-approves.
- Shell Recycle and provider-owned recursive deletion: when an enabled non-empty or protected-descendant row cannot be resolved without a recursive preflight, disclose at root scope before handoff ("This folder and its contents will be recycled. Its contents may include hidden, system or read-only items.") with Cancel. Do not build a recursive preflight to avoid this prompt.
- Delete rows govern requested Delete only. Managed Move source removal, Delete source (13a), RecycleUnavailable consent, emptied rename-merge folders and Pack/Unpack delete-after keep their own gates.
- Extraction honors the same collision default and protected rows as Copy. Either route Unpack conflicts through the arbiter or map the default onto the RS-05 job policy; the job policy alone has no protected-attribute exception. Read-only mounts stay read-only. Archive update and edit/write-back stay deferred.

### 7.8 T2 checklist

- [ ] **T2.0** Record decisions A–D in section 2.
- [ ] **T2.1 Settings and page.** `confirmations`, `fileOperations.defaultCollisionPolicy`, the Confirmation page, the relocated mirror control, notes, resources in all satellites, and `cmd_confirmation_preferences_` cases (toggle input, dirty/save/cancel/reload, accessibility, teardown).
- [ ] **T2.2 Start policy.** Carry the origin into `OperationConstruction`; resolve start policy per section 7.5; wire the D-13 start control; add the `InsufficientSpace`/`SpaceUnknown` producer (I35 R8.2); `cmd_confirmation_ingress_` cases asserting exact prompt and provider-call counts.
- [ ] **T2.3 Collisions, protected items, delete and archives.** Hidden/system class; policy-origin Replace; merge, delete and protected rows; root-scope disclosure; Unpack mapping; fix the receipt wording conflict; `ConfirmationPolicy` adversarial fixtures (replaced occupants, protected attributes, links, mixed providers, recursive trees, extraction, every On/Off combination that changes mutation).

Verify: Commands `cmd_confirmation_preferences_` and `cmd_confirmation_ingress_`, FileOps `ConfirmationPolicy` with the alternate volume, and the existing permanent-delete, collision-rule and archive families all pass; mandatory decisions never auto-accept.

## 8. Track T3 — messages (gated)

Starts after I60 W4.2 (shutdown prompt fences; the exit path will close Find before the shutdown latch) and I62 Slice 5 (RS-SM-21 Find search epoch) land, or are rebased onto.

| Row | Default | Meaning |
|---|---|---|
| **Close Find results** | Off | Asks only when closing discards nonempty results. |
| **Stop an active search** | On | Explicit Stop, or a new search replacing an active one. Never for an accepted close, teardown or session shutdown. Close plus active search is one **Stop searching and close Find?** question. |
| **Close RedSalamander** | Off | Idle user exit only. Active work keeps `ConfirmCancelAllFileOperations`; never stack a second dialog or cancel work from a suppressed message. |
| **Review User Menu commands before running** | On | Shows executable, expanded arguments, working directory and a bounded selection summary from the exact launch plan. Cancel starts no process and disposes only owned launch temporaries. Required-input dialogs still appear when Off. |
| **Create a missing folder when navigating** | On | Replaces `IDS_FMT_INVALID_PATH` with **Create and open** / Cancel only for a qualified writable provider and a well-formed path; revalidate no-follow ancestors at creation. Off creates the exact requested path without asking. Transfer destinations are not editable today, so no transfer wording ships. |

- [ ] **T3.1 Find and exit.** Evaluate policy before `_closeRequested`, cancellation, timer destruction and hiding; handle a search finishing while the question is open; use `OwnedShutdownSelfTest` for exit cases; `cmd_confirmation_messages_` cases with Cancel, accepted close, repeated `WM_CLOSE`, races and owner teardown.
- [ ] **T3.2 User Menu.** Insert the review between `BuildExternalLaunchPlan` and `LaunchExternalPlan`; never re-expand macros after acceptance; redact secret-bearing material from diagnostics.
- [ ] **T3.3 Missing path.** Navigation edit and full-path popup ingress only.

Verify: Commands `cmd_confirmation_messages_` pass with no leaked HWNDs, running searches, queued payloads or extra cancellations.

## 9. Coordination and incoming obligations

| Owner | Item | Rule here |
|---|---|---|
| [I64](FileOperations_CollectedCollisionsAndResiduals_2026-11-11.md) | Slice G (G-D1–G-D5 open) changes when collisions are asked | T2.3 waits for slice G or rebases onto it. |
| I64 | RX1 (D-13) | Decision D. |
| I64 | RB14 item-scoped policy receipts | Decided in T1.2; moves here if needed. |
| I63 B1.5 | Merge at identity-less locations | Covered by `directoryMerge` (section 7.2.1). |
| I35 R8.11 | `mirrorDecisionsInPane` relocates to "Show message" | T2.1. |
| I35 R8.2 | `InsufficientSpace`/`SpaceUnknown` producer | T2.2. |
| I35 R5.5 | Bridge/native route-parity self-test | T1.1. |
| I63 D-15 | Undo consumes typed per-item results | T1.1 provides them; undo stays deferred. |
| [I60](PreProduction_ReadinessAndSimplification_2026-11-07.md) | W4.2 shutdown fences; W4.3 off-UI-thread prompts; W4.5 Preferences `HasUnsavedChanges`; D-10 satellites; D-11 slot held during prompts; Wave 5 `EnterOperation` queue edits | T3 after W4.2; Change Attributes coverage after W4.3; Preferences edits (T1.3, T2.1) after or rebased onto W4.5; strings in all satellites; measure slot hold; `_queueOrderKey` stays the only ordering key. |
| [I62](ExplicitStateMachines_2026-11-10.md) | RS-SM-18 Preferences reload; Slice 5 Find | Preferences edits and T3 coordinate with them. |
| [I67](EcosystemAuditRemediation_2026-12-01.md) | Shared `FolderWindow.FileOperations.*` files; RS-05 Unpack | Rebase on its qualification fixes; T2.3 builds on RS-05. |
| [I50](CodeReview_MainMerges_2026-10-28.md) | H5 Local Delete stream-context race (open) | Land T2's delete rows after it, per the [folder quality review](../../Reviews/WIP_FolderQuality_2026-11-01.md). |
| [H3](Operation_FileOperations_LaterFeatures_2026-09-05.md) | History, link retargeting, Shell Copy/Move, Microsoft Drive same-endpoint Copy, MTP native Move | Stay in H3. |
| [I4](Operation_Astrolabe_TestContractArchitectureMigration_2026-07-17.md) | Test-contract migration | New tests use runtime boundaries. |

## 10. Test matrix and performance

Use the existing UIA, native-input wait, settings-artifact backup, TestSandbox, File Operations fixture/provider, conflict-pause and exact-ownership helpers. Never use an unrelated live window or real user files. Case names here are proposals.

| Area | Required assertions |
|---|---|
| Settings | Missing, default and partial objects; explicit non-default survives a round trip; wrong type and invalid enum keep the default with a diagnostic; defaults are not written; external reload; unrelated sections survive; failed Apply. |
| Preferences | Two section headers; every live row's visible and UIA state; no deferred rows; keyboard, pointer and UIA input; dirty, restore, Apply, Cancel; RTL and DPI. |
| Start | Each origin of section 7.5 On and Off; With Options always shows; one prompt when reasons overlap; Cancel before publication; changed selection or destination; clipboard sequence change. |
| Collisions | Every protected/ordinary combination including hidden+read-only; unknown attributes; links; rule, preset, Apply to all and single Replace on hidden/system; replacement target changed after an automatic decision; identity-less location gets the reduced set. |
| Delete | Empty, non-empty and unknown; protected descendants; host-walked vs Shell handoff with no recursive preflight; Recycle On vs Off; escalation per decision B; Delete source and Move cleanup get no extra Delete prompt. |
| Archives | Read-only mount; extraction collisions follow the default and protected rows; Unpack job-policy mapping. |
| Metadata | Content bytes equal in every successful fixture; unsupported vs transient vs unknown; Compatible vs Require; message On/Off changes prompt count only; sensitive loss gated on Copy after decision E; unassessed routes; existing merge-directory metadata untouched. |
| Results | Allowed loss is not Partial; skips are Partial; strict unmet requirement needs attention; verification and indeterminate results unchanged; source kept when required; no auto-dismiss of warnings. |
| Messages | Find close/stop combinations; completion race; new-search replacement; idle exit vs active work; OS shutdown never prompts; User Menu Cancel starts nothing. |
| Lifetime | Cancel during prompt loading, queued work, owner shutdown and provider callback; stale payloads ignored; no repeated mutation after a metadata failure; bounded owned-stage cleanup. |

Performance from T0 onward:

- Reuse `fileops.plan.construct_us`, `fileops.plan.admit_us`, conflict timings, Preferences render/input metrics and provider-call counters. Add `fileops.confirmation.resolve_us`, `fileops.confirmation.shown`, `fileops.confirmation.covered`, `fileops.confirmation.policy_action` and `fileops.metadata.outcome` only where existing metrics do not cover the need. Dimensions are finite enums and counts; no paths, credentials, arguments or clipboard contents.
- Policy resolution makes **zero provider calls** and keeps a fixed-size snapshot; measure 1, 100 and 1,024 selected roots. Proposed gate: p95 ≤ 1 ms, and no more than a 5% throughput regression in the median of five matched no-prompt compatible Local Copy runs.
- New staging selected by T1.2 is measured separately (staging bytes, extra I/O, queue high-water, cancellation latency), never compared as if it were the unchanged direct-final route.
- Report prompt wait time separately from engine time, including the time a task holds its transfer slot while waiting (I60 D-11).
- Preferences page and prompt input-to-visible p95 ≤ 50 ms after content is ready; no synchronous provider calls from page rendering or policy resolution.

## 11. Commands and environment

```powershell
.\test.ps1 -Explain
.\test.ps1                                   # affected scope while editing
.\Tools\Run-AllTests.ps1 -Suite FileOps -CaseFilter ConfirmationMetadata -AllowAlternateVolumeTestRoot -TestRoot X:\RedSalamander.Perf
.\Tools\Run-AllTests.ps1 -Suite FileOps -CaseFilter ConfirmationPolicy -AllowAlternateVolumeTestRoot -TestRoot X:\RedSalamander.Perf
.\Tools\Run-AllTests.ps1 -Suite Commands -CaseFilter cmd_confirmation_ -SelfTestRepeat 3 -SelfTestShuffleSeed 90818 -TestRoot X:\RedSalamander.Perf
.\test.ps1 -Mode PrePush                     # before pushing
.\Tools\Run-AllTests.ps1 -Suite Full -ValidationMode Fresh -AllowAlternateVolumeTestRoot -TestRoot X:\RedSalamander.Perf   # when a slice's closeout requires Full
.\Tools\Get-SpecInventory.ps1 -FailOnFindings -NoReports
.\Tools\Test-Changelog.ps1
git diff --check
```

- `X:\RedSalamander.Perf` is the owned, marked Perf root on the fixed local drive the user selected ([AGENTS.md](../../../AGENTS.md)); `REDSALAMANDER_TEST_ROOT` is a request, not authorization. The alternate volume comes from `config\machine-resources.json` in that root. The owner's machine has used a ReFS primary and an NTFS alternate; verify the marker and actual filesystem capabilities at run time and use Dummy capability fixtures where FAT, exFAT or cloud volumes are absent.
- Cases that take real focus, the cursor or the clipboard report PENDING_INTERACTIVE unless run with `-Interactive` after the person at the desktop agrees.
- Affected and family runs are iteration evidence; a slice's closeout uses the runner's required scope. Archive evidence under the TestRuns contract.

## 12. Authoritative specs and closeout

Update as each slice lands:

1. [UI_PreferencesDialog.md](../../UI/UI_PreferencesDialog.md) — Confirmation page, visible order, File Operations metadata policy and relocated mirror control (T1.3, T2.1).
2. [Core_Settings.md](../../Core/Core_Settings.md) and `Specs/SettingsStore.schema.json` — new keys, fallback, reload list (T1.3, T2.1, T3).
3. [FileSystem_FileOperations.md](../../FileSystem/FileSystem_FileOperations.md) — origin policy, policy-origin replacement and its receipt wording, hidden/system class, delete rows, metadata requirements, Copy consent, result truth (T1, T2.2, T2.3).
4. [UI_FileOperationsPopup.md](../../UI/UI_FileOperationsPopup.md) — start surface and D-13 control, combined prompts, new result rows, space producer (T1.4, T2.2).
5. [UI_CommandMenuKeyboard.md](../../UI/UI_CommandMenuKeyboard.md) and [UI_FolderView.md](../../UI/UI_FolderView.md) — routine command behavior, ellipsis convention if a routine command opens a dialog, Delete wording (T0.6, T2.2).
6. `UI_FindFilesWindow.md`, `Core_CompareDirectories.md`, `UI_FolderWindow.md` — Find, Compare, exit, User Menu and navigation (T2.2, T3).
7. [Plugins_VirtualFileSystem.md](../../Plugins/Plugins_VirtualFileSystem.md) and `Plugins_PluginAPI.md` — V3 extension and per-provider metadata support (T1.1).
8. `docs/FileOperations.md` — user-facing Delete, collision default and metadata policy.
9. [Testing_SelfTests.md](../../Testing/Testing_SelfTests.md), [Testing_PerformanceValidation.md](../../Testing/Testing_PerformanceValidation.md) and the consistency ledger.

Out of scope: archive write-back and update, NTFS compression and encryption commands, a general Always on Top command, email or two-file comparison tools, Compare timestamp semantics, exact ACL cloning or backup mode, new provider routes, Shell Copy/Move, history, collected collisions (I64), undo (I63 D-15) and whole-batch rollback.

Closeout: each track closes its own checklist with evidence linked here. Move this plan to Done only when T1, T2 and T3 are complete, or when the owner moves an unfinished track to a named WIP owner. Update the WIP index and H3 routing, and add the exact Done-path admission with its focused positive and neighbor-negative guard ([Specs/README.md](../../README.md)).

## 13. Completion and stop conditions

Complete when:

- [ ] T0 evidence is recorded and the two spec corrections have landed.
- [ ] Every published Copy and managed-Move item carries typed metadata truth; non-reporting routes are unassessed; known sensitive loss cannot publish direct-final before its required decision; Compatible omissions are never Partial; strict failures, verification and source retention stay visible.
- [ ] Decisions A–E are recorded, and every live row has a consumer and passing behavior coverage, with no inert settings.
- [ ] Every origin resolves through one policy; automatic replacement keeps exact authority; mandatory decisions remain.
- [ ] Performance evidence meets section 10, the required qualification for each slice passed, and specs, schema and resources agree.
- [ ] Deferred rows have a named WIP owner and are not claimed delivered.

Stop only the affected slice and report the concrete issue if a route cannot deliver exact conflict, publication or metadata evidence; if a safe action set cannot express the proposed automatic action; if a live row would need a deferred capability; or if an owner decision this slice depends on is unrecorded. Never improvise a path-based destructive fallback, silently weaken strict policy, ship a dead control or relabel an indeterminate outcome. Unrelated tracks continue while one is blocked.

This re-baseline reviewed code, specs and plan records at `4d7ab8f52`. It ran no application mutations, validated no live remote provider and proved no runtime performance. Facts marked inferred need T0 evidence.

## Appendix A. Earlier references

Frozen Done records and normative specs cite the 2026-09-08 numbering. It maps as follows:

| Earlier | Now |
|---|---|
| §1 purpose and decisions | Sections 1 and 2 |
| §2 current state | Section 3 |
| §3.1 Confirm on, §3.2 Show message (including "Show message" section) | Sections 7.2 and 8 |
| §3.3 non-suppressible conditions | Section 7.2.3 |
| §4 page and settings | Sections 6.2, 7.3 and 7.4 |
| §5.1–§5.3 resolution, origin, timing | Section 7.5 |
| §5.4 suppressed overwrite and merge, "reduced safe action set" | Section 7.6 and decision C |
| §6 Delete and archives | Section 7.7 |
| §6 Find, application close, missing paths, User Menu | Section 8 |
| §7.1–§7.3 metadata policy and features | Sections 6.1–6.3 |
| §7.4 publication and provider integration | Section 6.4 |
| §7.5 user-visible results | Section 6.5 |
| C0 | T0 |
| C1 | T2.1, plus T1.3 for `metadataPolicy` |
| C2 | T2.2; User Menu and missing paths in T3.2 and T3.3 |
| C3 | T2.3 |
| C4 | T3.1 |
| C5 | T1.1–T1.4 |
| C6 | Section 12 closeout |
