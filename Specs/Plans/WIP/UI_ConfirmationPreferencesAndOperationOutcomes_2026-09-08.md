# Confirmation preferences and accurate Copy/Move outcomes

Status: **ACTIVE, I18. T0 is ready. T1.1 is ready to start against the first matching T0 baseline. Owner decisions A–E are open. Sections 6–9 list the gates for later slices. Implementation has yet to start.**

Priority: **P1** for T0 and T1.1. Effort: T0 **S–M**, T1 **M–L**, T2 **L**, T3 **M**. Policy changes carry high implementation risk because they can affect object identity, replacement authority and source retention.

Planned at: `3dcf7ab167211451882f2c50e202aec68a5a4318`, 2026-09-08. **Re-baselined at `4d7ab8f52`, 2026-12-06**, after 1,418 commits. PR [#516](https://github.com/RedSalamanders/RedSalamander/pull/516) merged the re-scope. The 2026-12-06 review amendment checked the affected contracts and anchors against `a5a39f83a` (#517). The 2026-09-08 text remains in history: `git show 4d7ab8f52:Specs/Plans/WIP/UI_ConfirmationPreferencesAndOperationOutcomes_2026-09-08.md`. Appendix A maps its section and slice numbers, which frozen Done records still cite, to this revision.

Owner: this plan owns the Confirmation page, the confirmation-policy integration, the metadata policy and the typed metadata outcomes described here. Incoming ownership is listed in section 9. This is a **non-normative implementation proposal**: current contracts remain in force until the implementation, tests and authoritative-spec updates for a slice land together.

## 0. Re-baseline and start order

I35, I63, I66, I67 and I68 delivered part of the original scope. Section 4 identifies what to reuse.
PR [#360](https://github.com/RedSalamanders/RedSalamander/pull/360) fixed the Local Delete
reserve-worker context alias. The existing nested-root Delete regression carries that work forward.

1. Run the existing T0 witnesses, then characterize the native recursive Copy reporting boundary and
   the same selection over the bridge (§5). Retain the current raw outcomes and capture limitations.
2. Start T1.1 on that evidence (§6.6). Add observational metadata results first. Keep the remaining
   T0 ingress and collision work moving independently. Decisions A–E govern subsequent product behavior.

I18 has four tracks. T0 characterizes current behavior, T1 delivers metadata outcomes and policy,
T2 delivers confirmation preferences with their consumers, and T3 owns the individual Find, exit,
User Menu and navigation flows. There is no live Confirmation page or metadata-policy setting today.
Appendix A maps the earlier section and slice references.

## 1. Purpose, tracks and boundaries

Three concerns that a checkbox must not conflate:

1. **Operation confirmation**: the user reviews the operation, destination and applicable options before it starts.
2. **Mutation decisions**: an exact collision, protected item, changed object or dangerous consequence needs a decision when it becomes known. Confirming an operation does not authorize every later overwrite or loss.
3. **Result reporting**: whether content completed, which metadata was preserved, changed or lost, whether verification succeeded and whether the source remains. Hiding a message never changes those facts.

| Track | Scope | Status | Gate |
|---|---|---|---|
| **T0** | Characterize metadata producers, start inputs, Delete and collision handling. Route two authoritative-spec corrections. | Ready | Use existing fixtures on the available routes first (§5). |
| **T1** | T1.1 observational metadata outcomes and parity. Later slices own consent, strict preservation and corresponding result rows. | T1.1 ready to start | Start each route from its matching T0 evidence. T1.2 waits for E. T1.3–T1.4 follow their evidence, policy and Preferences gates (§6.6). |
| **T2** | Confirmation page, start policy, collision and Delete choices. | Gated by slice | Record the affected decisions A–D. Wait for I64 G on shared collision semantics. Ship each setting with a working consumer (§7.8). |
| **T3** | Find close/stop, idle exit, User Menu review and optional missing-folder creation. | Gated by flow | W4.2 and RS-SM-21 apply to Find and exit as described in §8. User Menu and navigation have their own acceptance gates. |

Retained boundaries:

- Permanent deletion, known security or data loss, uncertain identity and unresolved mutation outcomes are never silently accepted by a message preference.
- A complete Copy whose only shortfall is an allowed omission of ordinary metadata is never labelled **Partial** for that omission. This does not make a batch atomic or turn incomplete bytes, skipped files or failed verification into success.
- Ship a live control and its setting with the code that consumes it. Record proposed defaults for deferred capabilities in this plan.
- No plugin can suppress a host decision by choosing an origin. The host owns user-origin classification.

## 2. Owner decisions (open)

A–E are **OPEN**. The baseline column records shipped behavior and existing grants. The proposed
answers need a dated owner decision before changing that behavior. T0 and observational T1.1 can
proceed under current contracts.

| ID | Owner decision | Current baseline | Proposed answer | Gates |
|---|---|---|---|---|
| **A — OPEN** | Approve the opt-in start controls and decide defaults for new protected and non-empty Delete prompts. | I66's [target workflow](../Done/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md#target-workflow) starts routine transfers with captured defaults. Routine Recycle normally starts without a start prompt. Viewer Recycle and permanent-delete cases retain their owning decisions. | Keep routine Copy, Move, Paste, drop and Delete start controls **Off** by default. Decide protected and non-empty Delete separately. Keep the new non-empty and opaque-descendant checks opt-in for ordinary Recycle so routine Shell folder Recycle stays prompt-free by default. Confirm the default for known protected targets explicitly. | T2.1–T2.3 where a row changes. |
| **B — OPEN** | Adopt the shipped Recycle escalation scopes as I18's baseline, or approve a specific change. | I63 D-6 has **Delete all remaining permanently** for eligible, independently revalidated failures under the task/profile/root grant. I68 D-4 has a separate `RecycleUnavailable` approval per task and qualified source endpoint. Both already ship. | Keep both bounds and their existing per-item checks. Keep Delete source (13a) and Recycle escalation outside routine Delete preferences. | Any T2.3 change to Delete policy or escalation. |
| **C — OPEN** | Approve or defer a persistent unconditional **Replace** policy and decide the conditions it can cover. | 13b contextual Replace and 13c **Replace older** apply to qualified regular writable conflicts. 13c **Skip** and **Keep both** also cover eligible read-only regular conflicts. Issues currently aggregates accepted policy use. | Defer unconditional Replace from the first release. If approved later, add an opt-in preset through the same arbiter, with a distinct Settings origin and the exact per-item authority used for an offered replacement. Decide RB14 separately for any durable per-item receipt consumed by T1.2 or undo. | Unconditional Replace in T2.3. RB14 blocks only a consumer that requires it. |
| **D — OPEN** | Confirm D-13 and decide whether the first release remembers a default beyond the task. | `OperationAdmission::presetCollisionPolicy` accepts Ask, Skip, Replace older and Keep both. Ask is the existing default. No production start control sets it. I64 RX1 asks for owner confirmation. | Offer those four choices in **Copy/Move with Options** with **Ask** as the default. Keep the choice task-local in the first release. If persistence is approved, use one enum `fileOperations.defaultCollisionPolicy`, with a per-task override and the same Ask fallback. C owns a potential fifth value. | Start control and any persisted collision default in T2.2–T2.3. |
| **E — OPEN** | Decide whether and where Copy requires consent for known loss of MOTW, named streams or EA. | [Verification and metadata](../../FileSystem/FileSystem_FileOperations.md#verification-and-metadata) permits Copy to publish and records a Warning for known loss. Managed Move already gates sensitive loss on the owned stage and keeps the source on late unapproved loss. | Ask **Copy anyway / Skip item / Cancel** for known loss before publication on a route with a qualified gate. Bind the decision to the exact affected item and feature set. Use §6.4 to decide how unassessed and ungateable routes behave. Preserve the current EFS and Move rules. | T1.2 and any T1.3 behavior that changes sensitive-loss handling. |

Record each answer here as `Decision X (owner, yyyy-mm-dd): ...` with the approved scope and defaults.
A decision can approve a subset. Keep the other choices open.

## 3. Current state at the re-baseline

Anchors were re-baselined at `4d7ab8f52` and checked for this amendment against `a5a39f83a`. Prefer the named symbol because line numbers drift. "Verified" here means source or specification evidence. T0 records runtime observations separately.

### 3.1 Start and ingress

| Fact | Where | Consequence |
|---|---|---|
| The specs still say routine accepted-default Copy/Move does not invoke a generic confirmation. | `FileSystem_FileOperations.md` ingress table and routine-start rules (about line 526); `UI_FileOperationsPopup.md` (about line 527) | T2 changes product policy only if decision A says so. |
| `transferConfirmationRequired` no longer exists. `FileOperationState::StartOperation` takes `admission.requireConfirmation`, counts Copy-only plans, and has two branches: without the flag, a Copy-only Move gets its own question with Cancel as default; with it, `ConfirmNonRevertableFileOperation` shows the options plus the Copy-only notice. | `FolderWindow.FileOperations.State.Runtime.cpp` | Preserve the Copy-only Cancel default when wiring optional start policy. |
| Who sets `requireConfirmation`: F5/F6 pass `withOptions`; Paste, drop and the Move folder picker pass `false`; Find passes `false`; Compare sets it for Move only; Viewer Delete passes `true`. | `FolderWindow.FileOperations.cpp` (`StartFileOperationFromFolderView` and command handlers), `FindFilesWindow.cpp` | Each ingress row in section 7.5 maps to one of these call sites. |
| Shift+F5/Shift+F6 still open With Options; command IDs are stable. | `ShortcutDefaults.cpp`, `CommandRegistry.cpp`, `RedSalamander.cpp` | No ID or binding changes. |
| `FileOperationRequest::Origin` is reduced to a delete-only origin and never reaches transfer admission. | `FolderView.h`, `FolderWindow.FileOperations.cpp` | T2.2 carries the origin into `OperationConstruction`. |
| There is no right-drag Copy/Move menu; drop effects use Ctrl and Shift only. | `FolderView.DragDrop.cpp` | The original right-drag row is removed. |
| `OperationOptions` holds link policy, verify, execution mode and bandwidth. A value-only `OperationConstruction` sits beside `OperationAdmission`, which carries `presetCollisionPolicy` (seeded into the task by `SeedPresetCollisionPolicy`). No metadata policy exists. | `FolderWindow.FileOperationsInternal.h`, `FolderWindow.FileOperations.State.Conflict.cpp` | T1.3 adds the metadata policy; T2.2 uses admission as the start-surface hook after D. |
| The prompt ABI `HostFileOperationPromptOptions` has no collision or metadata field; it has reserved space. | `Common/PlugInterfaces/Host.h` | Extend in source-tree lockstep only if a plugin-hosted surface needs it. |

### 3.2 Collisions, protected items and merge

| Fact | Where | Consequence |
|---|---|---|
| Actions: Replace (Overwrite), Replace read-only, Replace link, Keep both (automatic sibling name), Skip, Retry, Cancel, Delete source (13a) and the Recycle escalation actions. There is no user-named Rename action. | `FolderWindow.FileOperationsInternal.h`; spec collision action table | Prompts and help use these names. |
| Bulk handling: one task-scoped Apply to all cache keyed by the typed scope (64 slots); contextual rules (13b: Replace older/newer/smaller/larger, Skip same size and date, Delete source rules); preset (13c). Rules evaluate before the checkbox cache; disagreeing grants force a visible decision. | spec invariants 13a–13c; `FolderWindow.FileOperations.State.cpp` | Section 7.5's precedence ladder includes them. |
| Replacement authority: bound object identity, else the expected occupant plus one replacing rename (`IFileSystemExpectedOccupantPublication`, `IFileWriterExpectedReplacement`); a changed occupant returns `ERROR_REVISION_MISMATCH` and asks again. I63 D-4's third level ("as Explorer") is not in the authoritative spec; Local states no fallback to writing over the occupant. | spec replacement rules | Where neither level is available, the reduced safe action set of section 7.6 still applies. |
| Spec wording conflict: invariant 3 accepts "a decision or a policy the user chose". The receipt paragraph near the collision table still says "a typed user decision". | `FileSystem_FileOperations.md` [Product invariants](../../FileSystem/FileSystem_FileOperations.md#product-invariants) and the legacy-flags paragraph | T0.6 routes a factual correction under existing authority. Any new replacement policy belongs to T2.3. |
| Only `FILE_ATTRIBUTE_READONLY` creates a protected class (`ReadOnlyRegularFileExists`). Nothing in the collision state reads `FILE_ATTRIBUTE_HIDDEN` or `FILE_ATTRIBUTE_SYSTEM`. The 13b rules apply to "regular writable collisions" and exclude read-only. | `FolderWindow.FileOperations.State.cpp` (verified: no hidden/system reference); spec 13b | Inferred: a Replace rule, preset or Apply to all can replace a hidden or system file without disclosing it. T0.3 characterizes this. |
| A folder onto an existing folder merges with no decision, including at identity-less locations (I63 B1.5). No `directoryMerge` concept exists. | spec invariant 7; I63 B1.5 | `directoryMerge` default Off matches today. |

### 3.3 Delete and archives

| Fact | Where | Consequence |
|---|---|---|
| Permanent Delete pins the selected roots, then asks on the task card. | spec [Delete and Recycle](../../FileSystem/FileSystem_FileOperations.md#delete-and-recycle); `StartOperation` | Unchanged. |
| Routine Recycle has no confirmation (pane, FolderView request path, Find). Viewer Recycle and a mixed permanent selection ask. `UI_FolderView.md` still says Delete runs "with confirmation". | `FolderWindow.FileOperations.cpp`, `FindFilesWindow.cpp`, `docs/FileOperations.md` | The FolderView wording is stale (T0.6). |
| I68: explicit SMB Recycle signals; RecycleUnavailable approval per task and source location; by-name delete keeps expected facts and selected membership. I63 D-6: Delete all remaining permanently. #506 and #508: Delete source for verified C-to-SMB moves and same-size repeats. | I68, I63, spec 13a | Decision B. |
| No non-empty-folder delete confirmation exists. The Shell Recycle handoff still passes selected roots without host enumeration (`DeleteToRecycleBinCore`). | `Plugins/FileSystem/FileSystem.FileOps.cpp` | Section 7.7's root-scope disclosure stays valid. |
| Mounted 7z is read-only. Unpack Replace is a job policy (Skip or Replace) committed per target through `CommitGuardedUserFile` (I67 RS-05); Unpack does not use the transfer collision engine. Copy out of a mounted archive does. Pack delete-after consent, the read-only stop and the 4,096-binding limit are I67 RS-09 behavior. | `FolderWindow.FileSystem.Commands.cpp`; `UI_CommandMenuKeyboard.md` | T2.3 preserves this job policy. A later archive parity slice needs the action matrix in §7.7. |

### 3.4 Metadata and results

| Fact | Where | Consequence |
|---|---|---|
| `FileSystemItemMutationResult` V3 carries lost, changed and informational masks plus the first failure. Native recursive Copy ORs these masks over objects under one selected root. The bridge has local transfer facts for individual objects. | [V3 ABI](../../../Common/PlugInterfaces/FileSystem.h), `DestinationMutationFacts` and `RecordNativeMetadataOutcome` in [FileSystem.FileOps.cpp](../../../Plugins/FileSystem/FileSystem.FileOps.cpp) | Widening the V3 root result alone leaves that scope intact. T0 and T1.1 establish how to report exact file results and truthful summaries. |
| Local direct-final Copy (`CopyFileWithRetainedFinalObject`) and the staged route both report V3. EFS loss fails closed. Loss of MOTW, named streams, EA or attributes publishes with `S_OK` and a Warning. | `Plugins/FileSystem/FileSystem.FileOps.cpp`; spec metadata table | Decision E; T1.2. |
| Managed Move asks on the identity-owned stage before publication; a late loss keeps the source and emits `FileOps.Metadata.LateMoveSourceRetained`. | spec [Verification and metadata](../../FileSystem/FileSystem_FileOperations.md#verification-and-metadata) | T1.2 reuses this gate for Copy. |
| Local supplies typed metadata outcomes through native V3 and `IFileSystemBoundMetadata` for the bridge. S3, Curl, cloud providers, MTP and 7z produce none. | `FolderWindow.FileOperations.State.cpp` (inferred for the non-Local routes) | T1.1 records them as unassessed, never preserved. |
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
| A missing navigation path shows `IDS_FMT_INVALID_PATH`. The transfer options prompt has no editable destination. | `NavigationView.Edit.cpp`, `NavigationView.FullPathPopup.cpp`, `FileOperationConfirmation.cpp` | The proposed offer applies to navigation only (T3.3). |

## 4. Delivered elsewhere: reuse, do not rebuild

| Delivered | By | Consequence here |
|---|---|---|
| Native Copy routes report lost/changed/informational masks to the host for the selected item or recursive root. The host uses the bridge severity taxonomy. | [I35](../Done/FileOperations_CopyMoveUxAndReliabilityReview_2026-10-11.md) S1b | Reuse the V3 summary for its existing scope. T1.1 adds leaf-level reporting only where the provider or bridge can supply it. |
| Severity taxonomy; ACL, owner and group inheritance as one Information note per task; unsupported timestamps/permissions as one note; route-neutral `metadata.<feature>.<outcome>`. | I35 R5.4, R5.5 | Section 6.3 states it as current behavior. |
| **Completed with warnings** caption and Warnings chip; `autoDismissSuccess` keeps warnings visible (D-5.3). | I35 R5.7, R9.8 | Section 6.5 drops the "add Completed with warnings" work. |
| `showInformationalNotes` and `mirrorDecisionsInPane` on the File Operations page. | I35 R5.3, R8.11 | T2.1 relocates the `mirrorDecisionsInPane` control to "Show message"; the persisted key stays `fileOperations.mirrorDecisionsInPane`. |
| Preset collision engine (`presetCollisionPolicy`). | [I63](../Done/FileOperations_UxFidelityAndPaneActivation_2026-11-10.md) B6, D-13 | Decision D. |
| Identity-less merge and replacement (expected occupant plus atomic rename). | I63 B1.5, B2, D-4 | Sections 7.5–7.6. |
| Contextual collision rules, direct Delete source repeat for known equal sizes regardless of date, the narrower same-size-and-date rule, practical Permanent Delete and RecycleUnavailable approval. | [I68](../Done/FileOperations_CollisionPoliciesAndPracticalDelete_2026-12-02.md) D-2–D-5; I63 D-5, D-6; #506, #508 | Decisions B and C; section 7.7. |
| Copy-only Move question before queueing; one Apply to all control; combined read-only/cleanup decision; staged pre-publication metadata consent for managed Move; `copyLinkPolicy` default; asynchronous Create Directory and Pack/Unpack with delete-after consent in their own surfaces. | [I66](../Done/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md) | T1.2 reuses the Move gate; section 7.5 treats these surfaces as owning dialogs. |
| Mutation ingress baseline inventory at `ac619f860`. | I66 [baseline inventories](../Done/FileOperations_WorkflowAndUxCoherenceStudy_2026-11-23.md#2-baseline-reference-inventories) | T0.4 refreshes it instead of re-enumerating every route. |
| Unpack Replace as a guarded job policy and Pack originals-kept warning. | [I67](../Done/EcosystemAuditRemediation_2026-12-01.md) RS-05, RS-09 | Reuse `cmd_guarded_output_and_unpack_policy_contracts` to protect archive behavior. §7.7 gives archive parity its own gate. |
| Local Delete reserve worker has its own context. | [I66 follow-up #360](https://github.com/RedSalamanders/RedSalamander/pull/360), `deleteStreamContexts` | Reuse `Phase7_DeleteItemsNestedRootsWake` as the T2.3 regression witness. |

## 5. Track T0 — characterization (ready)

Keep current policy and mutation behavior during characterization. Use owned fixture data and the
runtime boundaries in [I4](Operation_Astrolabe_TestContractArchitectureMigration_2026-07-17.md).
Record the expected current outcome and the observed outcome separately.

### 5.1 First work and evidence record

1. Confirm the source and build receipt. If source moved beyond `a5a39f83a`, check the V3 callback,
   Local aggregation and the bridge metadata producers for drift. Run the existing
   `FileOps_ReviewRemediationContracts` witness (§11), which exercises staged consent, late Move loss
   and the collision policy machinery. Use `FileOps_NotesMetadata` for I35's severity behavior under
   its runner admission. Reuse an exact source-bound receipt where the evidence contract permits it.
2. Exercise one Local recursive selection through native and bridge Copy with the same source shape
   and destination filesystem. Give only one regular child a selected feature such as a named stream.
   Independently verify each child's bytes and metadata, publication and source state. Record the
   actual reporting scope and the item or root attached to the warning. Toggle Verify to select the
   bridge as in I35 R5.5 and assert the resulting route. Reuse the controlled metadata loss fixture
   in [FileOps Notes](../../../RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.Notes.cpp)
   when the available filesystem cannot produce the difference. Extend the witness only for the
   recursive child-attribution gap.
3. Record one row per exercised route and fixture. Include source and binary identity, provider and
   filesystem capabilities, selected route (direct-final, staged or bridge), source feature evidence,
   report granularity and producer, findings before and after publication, exact terminal axes,
   warning category and observed prompt count. Link the run receipt. Mark source-only findings,
   unavailable capability and pending interactive work explicitly. Use the
   [run-evidence contract](../../Testing/Testing_RunEvidence.md) for preserved failures and curated evidence
   under [Measurements/TestRuns](../../../Measurements/TestRuns/README.md).

### 5.2 Checklist and exit

- [ ] **T0.1 Metadata producers and scope.** Inventory Local native Copy (single file, recursive
  root, direct-final and staged), bridge Copy/managed Move, S3, Curl, Google Drive, Microsoft Drive,
  MTP and Copy out of 7z. Track Unpack as a separate producer. For each, record whether a feature was
  checked, how a missing or zero report is interpreted, and whether the receipt describes one object
  or a root. Start the paired Local witness in §5.1 first. Use Dummy on the bridge to exercise a
  destination with no metadata interface. Record the scope of live-provider evidence actually available.
- [ ] **T0.2 Sensitive loss today.** Use owned fixtures that can distinguish MOTW, another named
  stream and EA. Record observed Copy publication and Warning behavior, managed Move consent before
  publication, and late-loss source retention. Verify Cancel leaves the pre-existing occupant and
  source intact. Record direct-final eligibility and the stages actually used. Mark a missing
  filesystem capability as unavailable with the exact reason.
- [ ] **T0.3 Protected destinations.** Characterize hidden, system and hidden-plus-read-only
  collisions under a one-item Replace, Apply to all, a contextual Replace rule and the seeded
  preset. Capture the typed class, offered/accepted action, exact occupant replaced or retained, and
  the Issues record. The absence of host-side classification alone is source evidence.
- [ ] **T0.4 Ingress and Delete.** Refresh I66's inventory at `ac619f860` for the routes in §7.5,
  pane/Find/Viewer Delete and Unpack. Record captured intent, the owning surface, provider calls,
  task publication, cut-list effects and prompt counts. Include read-only Recycle and the existing
  `Phase7_DeleteItemsNestedRootsWake` regression for Local Delete.
- [ ] **T0.5 Space.** Record `InsufficientSpace` and `SpaceUnknown` as policy rows without producers
  ([popup spec](../../UI/UI_FileOperationsPopup.md)). Record the available provider evidence before
  proposing trigger semantics in T2.2.
- [ ] **T0.6 Factual spec corrections.** Scope a small separate reconciliation against current
  behavior and the consistency ledger. Replace `UI_FolderView.md`'s blanket "with confirmation"
  Delete wording with the Recycle and permanent-delete cases. Clarify in the File Operations
  receipt paragraph that a typed answer or an applicable chosen policy can authorize a replacement
  after exact qualification. Retain the existing per-item mutation boundary.

### 5.3 Entry and completion

Start T1.1 on a route when T0.1 records its producer and report scope and the matching
baseline fixture is available. The first implementation slice uses the Local native/bridge pair in
§5.1. For a route missing per-file observations, begin with a truthful root summary or
`Unassessed` classification. T0.3–T0.6 and wider live-provider qualification can continue separately.

Close T0 with a source-bound route inventory and observed outcomes for the available fixtures.
List exact gaps with a reason and validation owner. Link the two spec corrections or their tracked
follow-ups. Verify the focused selectors execute their intended cases and the specification inventory
passes. This evidence characterizes the tested source and routes.

## 6. Track T1 — metadata outcomes and policy

### 6.1 Reporting contract

Keep the existing publication, verification, source disposition, cancellation and indeterminate
axes. Track metadata alongside them. Each observation has a scope (file, directory or selected-root
summary), feature, applicable treatment, capability (supported, unsupported or unknown), outcome,
and reason or error. Later policy slices can attach accepted risk scope. T1.1 reports the treatment
and facts of the current route.

- **Preserved** requires positive evidence for that feature on that object. Use **Absent** when the
  source inspection establishes absence and **Not applicable** for a feature outside the route's
  transfer semantics. Use **Changed**, **Omitted** or **Failed** for observed differences and
  **Unassessed** when evidence is missing. Capability and outcome are independent.
- Native recursive Copy's existing V3 masks remain selected-root summaries. A zero mask supplies
  no positive evidence of preservation or source absence. Keep the existing warning at its
  observed scope until exact child evidence is available.
- Report exact file and directory outcomes at the producer that observes them. Keep result
  aggregation separate from the event's object identity. Use bounded diagnostics and counters
  under the existing retention rules. If the detail cap is reached, count the omitted detail and
  preserve the truthful summary. Avoid retaining one entry per descendant for an entire task.

A completed content transfer can carry a metadata warning or a failed requirement. Recursive Copy
publishes per item. A later access failure, cancel, skip or denied decision can leave earlier
complete files at the destination with a partial task result. I63 D-15 routes undo and durable
per-item history to separate work.

### 6.2 Proposed metadata policy (T1.3)

Add `fileOperations.metadataPolicy` (`compatible` by default or `requirePreservation`) on **File
Operations** with one-task override in Copy/managed-Move options on applicable routes. Native Move
shows the setting as not applicable. Ship the key, control, route enforcement and result together.

| Policy | Ordinary metadata | Sensitive metadata | Result |
|---|---|---|---|
| **Compatible** | Attempt ordinary attributes and timestamps. Apply existing provider precision and inheritance semantics. Record documented unsupported basic metadata as Information and true unexpected failures as Warnings. | Keep current Copy warnings and Move gates until E authorizes a change. | Report complete content and existing severity. Only the aggregate's actual warnings require **Completed with warnings**. |
| **Require preservation** | Require evidence for each applicable requested feature within provider semantics. Resolve unknown support on the worker where possible. Refuse an unmet or unprovable requirement before publication wherever the selected route permits that determination. | Retain EFS and Move protections and apply the approved scope of E. Keep exact ACL/owner cloning outside the requested features. | Report **Needs attention — required metadata not preserved** separately from content and publication. Keep the managed-Move source when a requirement is unmet. |

An opt-in strict request needs a route that can enforce it. For an unsupported request, explain the
unmet requirement and let the user make a new explicit choice of Compatible. A late failure records
the actual publication and source facts. The engine completes the current result without replay.
Defined provider timestamp precision differences remain Information.

### 6.3 Feature treatment

| Feature | Treatment |
|---|---|
| Default data stream | Always the complete logical content. A short write is a content failure, not permitted metadata loss. Verification stays an independent result. |
| Ordinary attributes and timestamps | Best effort under Compatible; required within documented precision under Require preservation. A transient failure is distinct from known unsupported capability. Do not transfer staging-only Hidden or Temporary state as user metadata. |
| Directory metadata | Restore supported timestamps deepest-first for created directories. Do not overwrite a pre-existing merge destination's attributes or timestamps. |
| NTFS compression | Destination inherits its parent on Copy and managed Move; native same-volume Move keeps the object. Never a note or a loss (current behavior). |
| ACL and owner | Destination inheritance (current behavior): inheritance differences are one Information note per task; a protected source DACL replaced by inheritance, or an unreadable descriptor, is a Warning. Exact cloning is out of scope; strict mode never claims a security clone. |
| Named streams and EA | They may contain data. Today Copy publishes with a Warning at the scope of the available evidence and managed Move asks on the stage. Copy uses the pre-publication gate only within the scope approved in E. |
| MOTW | Security-significant. Apply the same gate as named streams and combine MOTW with its backing stream in one decision. Message preferences control display only. |
| EFS | Never silently decrypt. Local direct-final Copy fails closed; this plan adds no plaintext output. Existing consent and source-retention rules for other routes remain. |
| Sparse allocation | Preserve where supported. Logical inflation is a space decision before writing; an ordinary-metadata setting cannot approve it. |
| Placeholders | Recall only through the existing hydration gate. Preserve the BR-4 parallel-worker regression. |
| Links | Copy Preserve/Skip and literal Move semantics are unchanged. A link is not an ordinary metadata bit. |
| Remote and archive metadata | Use advertised and observed support. A read-only destination is an unsupported operation, not "copy while ignoring options". Unreported metadata is unassessed. |

### 6.4 Publication and provider integration

T1.1 is observational. Keep current route selection, publication, consent and source cleanup while
introducing the reporting contract. Reuse bridge observations before they are summarized. Preserve
V1/V2/V3 receipt prefixes and their current semantics. If T0 confirms that no existing native leaf
callback carries the facts, add a versioned per-object report at the Local leaf's terminal boundary.
Correlate it with the task and selected root and validate its size and enums. Update provider and
host consumers in source-tree lockstep if the boundary changes. A route without that evidence
keeps its existing root summary or `Unassessed` scope.

The following table defines the proposed enforcement boundaries for T1.2 and T1.3. Apply Copy
sensitive-loss rows only after E records the affected features, actions and routes. Ordinary
strict enforcement also needs evidence of the provider's feature semantics and publication
boundary before the option can ship on that route.

| Finding | Compatible | Require preservation or required consent |
|---|---|---|
| Known sensitive loss before publication on a qualified route | Apply the current Copy warning or Move gate. Under the proposed E choice, reuse the exact owned stage and ask Copy anyway, Skip item or Cancel before final publication. | Resolve the required decision on the affected object. Refuse an unmet strict requirement before publication. Keep the existing EFS and Move gates. |
| Unknown support or unavailable assessment | Continue under the current Compatible path and record `Unassessed`. A missing report alone leaves E's known-loss question inapplicable. | Assess on the worker when possible. If the route cannot prove a required feature or gate known loss where a decision is required, refuse the affected publication with a typed reason and retain the source. |
| Direct-final eligibility | Retain the current route in T1.1. When enforcement ships, keep direct-final for items whose available evidence proves it can satisfy the accepted policy without a later pre-publication decision. | Where proof or a required decision arrives only on a stage, use the existing qualified owned-stage path. Refuse before publication when neither boundary is available. |
| Metadata failure discovered after final publication | Report the actual result and existing severity. Keep the source on late unapproved sensitive Move loss. | Report the unmet requirement, actual destination publication and retained managed-Move source. Carry any verification or indeterminate outcome independently. Finish without replaying Copy. |

A settings policy or a collision aggregate supplies no new mutation authority. I64 RB14 concerns a
durable item-scoped policy record. Resolve it with the first consumer that needs it, independent
of the exact per-item authority already required for replacement and source removal.

### 6.5 Remaining result rows

Already delivered and unchanged: Completed; Completed with warnings for allowed ordinary loss; Partial for skips; verification failure or unavailability; Copied, source kept; Indeterminate and Retained incomplete. Still to add:

| Scenario | Presentation |
|---|---|
| Unsupported ordinary feature under Require preservation | **Needs attention — required metadata not preserved**; content and publication state stay exact; a managed-Move source is kept. |
| Sensitive loss accepted under decision E | **Completed with warnings** with a localized detail for the affected feature and the accepted scope. |
| Route that reports no metadata | Record `Unassessed` in T1.1. Any "metadata not assessed" presentation uses the existing Information-note policy. |

Derive any new aggregate from typed axes; do not change existing numeric or public enum meanings. Deduplicate warnings by item and feature. Attention states are never auto-dismissed. The separate "also dismiss canceled" option (I35 R9.8) remains optional and outside this plan.

### 6.6 T1 checklist and first reporting slice

- [ ] **T1.1 Typed outcomes (ready on the matching T0 baseline).**
  1. Adapt the bridge's per-object observations and the Local native single-file report to the
     contract in §6.1. Keep the recursive V3 summary intact. Use T0.1 to identify the native
     terminal leaf reporting boundary and implement the bounded report in §6.4 when it is needed.
  2. Consume these results through the existing host metadata classification. Preserve severity and
     task-result rules. Attach exact metadata detail only when the producer identified that object.
     Mark the unsupported coverage explicitly where the route has no report.
  3. Add the I35 R5.5 parity witness in the existing FileOps harness. Drive the same two-child
     selected tree through Local native and bridge Copy. Supply only one child with an independently
     observed omission. Assert role and feature, affected path, unchanged sibling and equal
     destination content bytes. Record the path taken and independent publication/verification
     facts. Use an owned filesystem with the needed capability or a bounded test fault at the
     metadata boundary. Report the latter as fixture evidence with its scope.
  4. Exercise a legacy recursive summary, a zero-mask report and an unassessed provider. Assert
     truthful scope, no invented child identity and distinct outcomes for assessed presence,
     proven absence and lack of coverage. Include controls for cancellation/skip, shared parallel
     reporting, warning dedupe and result presentation. If an ABI changes, check active legacy
     prefixes, invalid sizes and unsupported enums in the focused plugin contracts.
  5. Finish when the Local native/bridge parity witness and the absence/unassessed controls pass
     against the changed binary, the report remains bounded under recursion, the existing
     `FileOps_ReviewRemediationContracts` still passes and the protected no-prompt Copy route meets
     §10. Record what each remaining provider supplies. Update the reporting contract and evidence
     anchors in §12. This slice keeps consent, strict-mode settings and publication routing outside
     its change.
- [ ] **T1.2 Copy sensitive-loss consent** (after E). Verify the approved feature and route matrix
  in §6.4 with exact stage/occupant checks and unchanged EFS/Move semantics. Resolve RB14 if a
  consumer needs a durable item-scoped record. Measure new staging separately.
- [ ] **T1.3 Require preservation** (after T1.1 and §6.4 route proof). Land the applicable policy,
  settings, schema, Preferences and options override with the consumer. Start after or rebase onto
  I60 W4.5 and coordinate with I62 RS-SM-18. Use the approved E scope for any change to
  sensitive-loss behavior.
- [ ] **T1.4 Results.** Ship each new policy's result row with that policy. Verify complete bytes,
  warnings, unmet requirements, skips, verification and source retention as independent facts.

Use the commands and admission rules in §11. New witness names are proposals until registered.

## 7. Track T2 — confirmation policy and Preferences page (gated)

Record A–D where a slice depends on them (§2). Coordinate Preferences changes with W4.5 and RS-SM-18. Shared collision changes wait for I64 G or a reviewed rebase onto its contract. The existing Local Delete worker regression is a qualification witness for T2.3.

### 7.1 Page

Add **Preferences > Confirmation** immediately after File Operations, with **Confirm on** and **Show message**. Introduce the page with its first working control and explanatory notes for §7.2.3. Put later rows on the page with their runtime slices.

### 7.2 Rows and defaults

“On” shows the confirmation or message under that row's approved conditions. Display “Always” as explanatory text for required decisions. The values below are proposals. Record the approved defaults and trigger scope before adding each control.

#### 7.2.1 Confirm on

| Row | Default | Today | Meaning |
|---|---|---|---|
| **Copy operations (menu and keyboard)** | Off | Same | F5 and command-based Copy show the options surface before starting. |
| **Move operations (menu and keyboard)** | Off | Same | F6 and command-based Move. A known Copy-only route always asks (current behavior). |
| **Paste files** | Off | Same | Every file-paste entry point. Text paste is unaffected. When On, show the captured clipboard operation and destination before consuming a cut list. |
| **Drag-and-drop transfers** | Off | Same | Internal and inbound drops handled by the app, including modifier-resolved Copy/Move. |
| **Delete files and directories** | Off | Same | On adds a Recycle confirmation; today none exists for pane, FolderView or Find Delete. |
| Permanent deletion | Always | Same | Shift+Delete, non-recyclable deletion and archive cleanup consent. Escalations follow decision B. |
| **Delete non-empty directories** | Off (proposed under A) | On adds a prompt | An enabled row can ask even when the routine Delete start row is Off. A defines when known contents or an opaque root require the question. |
| **If a file already exists** | Ask | Engine default | D proposes Ask, Skip, Replace older and Keep both in Copy/Move with Options. Show a Preferences choice only if D approves persistence. C owns a potential unconditional Replace value. Unpack follows §7.7. |
| **Delete hidden or system files** / **directories** | Open under A | Adds a prompt | Use the object's no-follow attributes, including descendants actually observed by the worker. A separately approves any opaque-root disclosure for unobserved descendants. |
| **Overwrite hidden or system files** | Open under A and C | Adds a prompt | Apply protected-item checks to the exact mutation offered by the arbiter, including rules, presets and Apply to all. T0.3 characterizes the class. Define observable On/Off behavior before shipping a toggle. |
| **Delete read-only files** | Open under A and B | Permanent Delete already asks when the provider reports a read-only blocker | Preserve the existing typed decision for clearing read-only. Add a row only when it has a distinct approved behavior. T0.4 records the Recycle case. |
| **Overwrite read-only files** | Open under C | **Replace read-only** is already a distinct offered action | Apply protections when the action replaces the occupant. Use one prompt when both read-only and hidden/system reasons apply. Define any change to the existing action through C. |
| **Merge directories** | Off | Same | Off keeps today's silent merge, including identity-less merges (I63 B1.5). On asks once for the selected merge subtree; child collisions keep their own rules. A folder on a file is never a merge. |
| **Review User Menu commands before running** | On | Adds a prompt | Ships with T3.2. |
| Compress/uncompress, encrypt/decrypt | Deferred, On when supported | Not available | Change Attributes disables them today. Copy compression inheritance never uses these rows. |
| Change Attributes | Covered by its dialog | Same | No new row. |

#### 7.2.2 Show message

| Row | Default | Meaning |
|---|---|---|
| **Some selected attributes or options cannot be preserved** (`metadataCompatibility`) | On (proposed) | Show known ordinary omissions as an advisory in an existing applicable prompt. Off omits the advisory and leaves the captured policy and exact result details in force. Ship with the relevant T1 reporting consumer. |
| **Mirror decisions in the pane** | On | Relocated from File Operations (I35 R8.11); the persisted key stays `fileOperations.mirrorDecisionsInPane`. |
| **Close Find results**, **Stop an active search**, **Close RedSalamander**, **Offer to create a missing folder when navigating** | See section 8 | Ship with T3. |
| Close an archive with edited files; Update an existing archive; Always on Top | Deferred | No edit/write-back lifecycle, archive update or general Always on Top command exists. |
| Compare one/two-hour differences; Email selected files | Excluded | No such feature or command. |

#### 7.2.3 Conditions no preference suppresses

Explain these beneath the two sections:

- Permanent deletion; escalations follow decision B and remain typed decisions.
- Exact destination link or type mismatch, same-object or self-descendant conflicts, missing identity or authority, and changed objects.
- EFS plaintext exposure, approved sensitive-loss gates for MOTW, named streams and EA, existing security-weakening decisions and required verification failures.
- Sparse inflation, hydration, insufficient or unknown space, overlap/interlock and owned-artifact decisions.
- Unknown commit outcomes and retained incomplete content.
- Unsaved edits and settings, and pending work at exit. An accepted owning dialog covers the same decision once.

### 7.3 Page design

- Category **Confirmation**, inserted after File Operations in both the category enum and the visible order of [UI_PreferencesDialog.md](../../UI/UI_PreferencesDialog.md).
- Follow the File Operations page's own DxUi toggle-card pattern; there is no shared toggle card to reuse.
- Every live row is a labelled toggle (or, for "If a file already exists", a choice control) with help that says what Off does. Notes expose text, not TogglePattern.
- Keyboard (Tab, Shift+Tab, Space), pointer, UIA TogglePattern, stable automation IDs, accessible names and help, high contrast, RTL and 100/150/200% DPI.
- Preferences has no search index. This plan does not build one.
- Restoring defaults updates only the draft. Mutation policies are captured at task admission. The pane decision mirror retains its live presentation behavior after Apply or reload.
- Every new string is translated in the four shipped satellites (cs-CZ, fr-FR, ja-JP, sk-SK) before the production cut (I60 D-10).

### 7.4 Settings contract

Add optional `confirmations` members within `schemaVersion` 16 with their runtime consumers.
Proposed keys under `confirmations.confirmOn` are `copy`, `move`, `paste`, `dragDrop`, `delete`,
`nonEmptyDirectoryDelete`, `hiddenSystemFileDelete`, `hiddenSystemDirectoryDelete`,
`hiddenSystemFileOverwrite`, `readOnlyFileDelete`, `readOnlyFileOverwrite`, `directoryMerge` and
`userMenuCommand`. The approved rows and defaults come from A–C and §8. An open or deferred row
stays out of the schema, Preferences and writer.

Under `confirmations.showMessage`, add only the active advisory and flow choices when they land
(`metadataCompatibility`, `closeFindResults`, `stopSearch`, `closeApplication` and
`offerCreateMissingFolder`). The optional persisted collision default belongs to
`fileOperations.defaultCollisionPolicy` if D approves it. T1.3 owns `fileOperations.metadataPolicy`.
Keep `fileOperations.mirrorDecisionsInPane` with its current default, persisted key and live
presentation consumer.

- Follow [Core_Settings.md](../../Core/Core_Settings.md). Use defaults for missing members,
  diagnose invalid types or enum values, omit default values in the canonical writer and preserve
  unknown top-level keys.
- Include present `confirmations` fields in the disk-authoritative reload and Preferences-owned
  projections. Trace each field through the model, schema, parser, writer, draft, dirty detection,
  save merge, Apply/OK and the specific runtime notification. Cancel discards the draft and failed
  Apply stays dirty. Add field cases to `Commands.Tests.Settings.cpp`.
- Under A's proposed routine defaults, existing installations retain current routine starts.
  Any agreed new protected or non-empty default changes the corresponding actions. In particular,
  an enabled opaque-descendant check can add a prompt to ordinary Shell folder Recycle. State the
  affected routes explicitly in the user guide and change fragment.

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
| F2, Batch Rename, Change Case | Editor commit / preview Run (I60 D-07) / options | Keep the current owning flows and typed collision checks. D's first start control applies to Copy and Move only. |
| Change Attributes | Its dialog | Acceptance covers values and recursive scope; depends on I60 W4.3's off-UI-thread prompt marshaling. |
| Pack / Unpack | Archive options dialog | Section 7.7. |
| User Menu | `userMenuCommand` | T3.2. |

Item decision precedence: qualify the route and build its offered actions with mandatory risk and protected-item checks. Evaluate applicable 13b rules and 13c presets against those actions, then the eligible Apply to all cache. Agreeing grants apply once. Disagreement forces a visible decision that bypasses the cache. Apply protected-occupant checks to replacements while preserving qualified Skip and Keep both when they leave that occupant intact.

Timing: routine confirmation happens before task publication and clipboard consumption; render cheap known facts and label unknown counts as unknown; never enumerate a tree to fill the dialog. Selection, endpoints, options and policy are immutable after acceptance. Cancel publishes no task, performs no mutation and consumes no cut list; a clipboard sequence change refuses stale acceptance. Permanent Delete and item-dependent questions stay on the task card before the affected mutation. Combine reasons known at the same boundary into one prompt. One actionable prompt per task through the existing arbiter. A task holds its transfer slot while a prompt waits (I60 D-11). Closing the popup is hide, not consent; closing a synchronous start confirmation is Cancel.

### 7.6 Replacement authority and policy

If C authorizes an unconditional **Replace** preset, add it through the 13b/13c arbiter as a
distinct policy origin. Evaluate each item's eligibility before applying the preset.

| Observed conflict | Proposed result |
|---|---|
| Writable ordinary regular file, Replace offered, qualified exact or expected-occupant authority | Apply the accepted preset once to that occupant. |
| Hidden/system, read-only, link, type mismatch or unknown attributes | Use the stricter offered actions for the current item. Keep the existing safe Skip and Keep both behavior where eligible. |
| Missing replacement authority | Offer the qualified reduced set, such as Skip, supported Keep both and Cancel. |
| Changed destination or conflicting grants | Refine the current occupant again. Disagreement follows the visible decision path. Retry retains its proof requirements. |

Per-item replacement authority follows the existing no-follow bound or guarded expected-occupant
path. An aggregate Issues row accounts for applications of the policy. RB14 separately owns any
new durable item-scoped reporting record.

`directoryMerge` On asks once for the selected, disclosed merge subtree and eligible class. Child
conflicts retain their own authority. Routine Delete Off skips the optional Recycle start question.
Protected and permanent decisions retain their independent gates.

### 7.7 Delete and archives

- Combine known reasons for selected roots in the initial Recycle or Permanent Delete surface.
  Host-walked recursive work checks enabled protected conditions and non-emptiness on workers before
  mutating the subtree. Use first-child discovery for non-emptiness and report unknown explicitly.
- Keep ordinary Shell Recycle eligible for the current prompt-free default. If A approves an
  enabled row covering opaque descendants, disclose the scope before Shell or provider handoff.
  Name only the relevant unobserved classes, explain that the question covers the selected root,
  and offer Cancel. Preserve the existing no-recursive-preflight path.
- Delete rows govern requested Delete. Managed Move cleanup, Delete source (13a), both shipped
  Recycle escalation scopes and archive delete-after retain their owning authority.
- Preserve the I67 RS-05 Unpack **Skip / Replace existing files** job policy and guarded publication
  in ZIP and 7-Zip. Archive parity needs an explicit action and protection matrix for both formats,
  timestamp evidence for Replace older and per-target publication evidence. When those are defined
  and approved, land parity as its own slice with both archive fixtures. Copy out of a read-only
  mount uses its qualified transfer route.

### 7.8 T2 checklist

- [ ] **T2.0 Decisions.** Record the scope and defaults approved for each affected row under A–D.
- [ ] **T2.1 Page and first working settings.** Introduce the page with its first live consumer. For
  a start setting, land the setting and the relevant T2.2 ingress in the same change. Move the
  existing mirror control with its unchanged live consumer and persisted key. Verify draft,
  Apply/Cancel, external reload, localization, accessibility and teardown.
- [ ] **T2.2 Start-policy consumers.** Carry the host-classified origin into
  `OperationConstruction` and wire the admitted start rows with their option or owning-dialog
  behavior. Add the D-13 task control after D. Add the capacity producer separately after defining
  the worker evidence, applicable routes and actions for known shortfall and unknown capacity
  (I35 R8.2). Verify prompt, provider call, enqueue and cut-list counts per origin.
- [ ] **T2.3 Mutation-policy consumers.** Land each approved protection, Delete or merge control
  with its consumer. Apply §7.6 only for an accepted C scope. Coordinate shared collision code with
  I64 G. Exercise changed occupants, hidden/system plus read-only, links, mixed providers, recursive
  roots and the Local reserve-worker regression from #360. Adopt both B scopes as baseline until the
  owner approves a change. Qualify archive parity separately under §7.7.

Use the proposed `cmd_confirmation_preferences_` and `cmd_confirmation_ingress_` Commands cases and
the FileOps `ConfirmationPolicy` cases when registered. Rerun the existing permanent-delete,
collision-rule and archive witnesses applicable to the change.

## 8. Track T3 — individual confirmation flows

T3.1 Find and exit depend on I60 W4.2 (close handling before the shutdown latch) and the affected
I62 Slice 5 Find search-epoch work (RS-SM-21). T3.2 and T3.3 use their own entry conditions below.

| Row | Proposed default | Meaning |
|---|---|---|
| **Close Find results** | Off | Ask only when closing would discard nonempty results. |
| **Stop an active search** | On | Ask on explicit Stop or replacement by a new search. User-close combines applicable stop and close reasons in one decision. Accepted close and session shutdown follow the owning transition. |
| **Close RedSalamander** | Off | Apply to idle user exit. Active work retains its existing cancellation decision. |
| **Review User Menu commands before running** | On | Show executable, expanded arguments, working directory and a bounded selection summary from the exact launch plan. Required-input dialogs retain their own role. |
| **Offer to create a missing folder when navigating** | On (proposed) | On offers **Create and open** or Cancel for a proven missing leaf under a qualified existing parent. Off preserves the navigation failure and publishes zero creates. |

- [ ] **T3.1 Find and exit.** Evaluate policy before `_closeRequested`, cancellation, timer
  destruction or hiding. Bind any accepted question to the active search epoch and window.
  Exercise close/stop combinations, a search finishing during the question, repeated `WM_CLOSE`,
  application shutdown and Cancel. Use `OwnedShutdownSelfTest` for exit cases.
- [ ] **T3.2 User Menu.** Use the exact `BuildExternalLaunchPlan` result for review and dispatch.
  Check accepted and canceled launches, dismiss/owner teardown and ownership of launch
  temporaries. Cancel starts zero processes and disposes only owned launch temporaries. Redact
  sensitive material from diagnostics.
- [ ] **T3.3 Missing folder.** Replace the edit and full-path popup's Boolean validation at this
  decision boundary with a typed result that distinguishes a missing leaf, malformed path,
  unavailable provider, access error and existing non-directory. For a qualified writable route,
  send the explicit acceptance to the existing Create Directory admission/worker. Revalidate the
  provider, existing parent and exact non-follow leaf at the worker before creation. Open only
  after the exact request succeeds while the navigation owner and request still match. Check
  Off, Cancel, invalid/denied/unknown paths, parent or occupant changes and a superseded request.

Register focused Commands cases for each flow. Assert in their outcomes the counts of created
directories, processes, cancellations and pending payloads as applicable.

## 9. Coordination and incoming obligations

| Owner | Item | Rule here |
|---|---|---|
| [I64](FileOperations_CollectedCollisionsAndResiduals_2026-11-11.md) | Slice G (G-D1–G-D5 open) changes when collisions are asked | Coordinate T2.3 shared collision changes with G. T0, T1.1 and unrelated ingress/settings consumers can proceed on their own gates. |
| I64 | RX1 (D-13) | Decision D. |
| I64 | RB14 durable item-scoped policy reporting | Assign with the first T1.2 or undo consumer that needs it. T1.1 describes observed outcomes. |
| I63 B1.5 | Merge at identity-less locations | Covered by `directoryMerge` (section 7.2.1). |
| I35 R8.11 | `mirrorDecisionsInPane` relocates to "Show message" | T2.1. |
| I35 R8.2 | `InsufficientSpace`/`SpaceUnknown` producer | Separate T2.2 change with worker evidence and defined actions. |
| I35 R5.5 | Bridge/native route-parity self-test | T1.1. |
| I63 D-15 | Undo consumes typed per-item results | T1.1 provides them; undo stays deferred. |
| [I60](PreProduction_ReadinessAndSimplification_2026-11-07.md) | W4.2 shutdown fences; W4.3 off-UI-thread prompts; W4.5 Preferences `HasUnsavedChanges`; D-10 satellites; D-11 slot held during prompts; Wave 5 `EnterOperation` queue edits | T3.1 sequences against W4.2. Change Attributes coverage needs W4.3. Preferences edits land after or rebase onto W4.5. Localize new strings in all satellites, measure slot hold and keep `_queueOrderKey` as the only ordering key. |
| [I62](ExplicitStateMachines_2026-11-10.md) | RS-SM-18 Preferences reload; Slice 5 Find | Preferences edits coordinate with RS-SM-18. T3.1 Find sequences against RS-SM-21. |
| [I67](../Done/EcosystemAuditRemediation_2026-12-01.md) | Shared `FolderWindow.FileOperations.*` files; RS-05 Unpack | Preserve the RS-05 guard and #514/#517 qualification fixes. Archive parity follows §7.7. |
| [I50](CodeReview_MainMerges_2026-10-28.md) / I66 | H5 Local Delete stream-context alias was fixed in [#360](https://github.com/RedSalamanders/RedSalamander/pull/360) | Reuse the focused `Phase7_DeleteItemsNestedRootsWake` witness. The implementation is present. Wider I50 qualification remains with I50. |
| [H3](Operation_FileOperations_LaterFeatures_2026-09-05.md) | History, link retargeting, Shell Copy/Move, Microsoft Drive same-endpoint Copy, MTP native Move | Stay in H3. |
| [I4](Operation_Astrolabe_TestContractArchitectureMigration_2026-07-17.md) | Test-contract migration | New tests use runtime boundaries. |

## 10. Test matrix and performance

Use the existing UIA, native-input wait, settings-artifact backup, TestSandbox, File Operations fixture/provider, conflict-pause and exact-ownership helpers. Never use an unrelated live window or real user files. Case names here are proposals.

| Area | Required assertions |
|---|---|
| Settings | Missing, default and partial objects; explicit non-default survives a round trip; wrong type and invalid enum keep the default with a diagnostic; defaults are not written; external reload; unrelated sections survive; failed Apply. |
| Preferences | Two section headers; every live row's visible and UIA state; no deferred rows; keyboard, pointer and UIA input; dirty, restore, Apply, Cancel; RTL and DPI. |
| Start | On and Off for each implemented origin, With Options always shown, one prompt for overlapping reasons, and Cancel or stale selection/clipboard before task publication. |
| Collisions | Every protected/ordinary combination including hidden+read-only; unknown attributes; links; rule, preset, Apply to all and single Replace on hidden/system; replacement target changed after an automatic decision; identity-less location gets the reduced set. |
| Delete | Empty, non-empty and unknown; protected descendants; host-walked vs Shell handoff with no recursive preflight; Recycle On vs Off; escalation per decision B; Delete source and Move cleanup get no extra Delete prompt. |
| Archives | Preserve read-only mounts and both guarded Unpack Skip/Replace paths. A later parity change asserts the explicit ZIP and 7-Zip action/protection matrix. |
| Metadata | Compare exact content bytes and per-object metadata for Local native and bridge. Exercise selected-root summaries, zero masks, unavailable capability and parallel delivery. For later policy slices, verify the approved strict, consent and advisory behavior separately. |
| Results | Allowed loss is not Partial; skips are Partial; strict unmet requirement needs attention; verification and indeterminate results unchanged; source kept when required; no auto-dismiss of warnings. |
| Messages | Find close/stop combinations, completion race, new-search replacement, idle exit, active work and OS shutdown. Check zero launch on User Menu Cancel and zero create on missing-folder Off, Cancel or uncertain eligibility. |
| Lifetime | Cancel during prompt loading, queued work, owner shutdown and provider callback; stale payloads ignored; no repeated mutation after a metadata failure; bounded owned-stage cleanup. |

Performance from T0 onward:

- Reuse `fileops.plan.construct_us`, `fileops.plan.admit_us`, conflict timings, Preferences render/input metrics and provider-call counters. Add `fileops.confirmation.resolve_us`, `fileops.confirmation.shown`, `fileops.confirmation.covered`, `fileops.confirmation.policy_action` and `fileops.metadata.outcome` only where existing metrics do not cover the need. Dimensions are finite enums and counts; no paths, credentials, arguments or clipboard contents.
- T2 policy resolution makes **zero provider calls** and keeps a fixed-size snapshot. Measure 1, 100 and 1,024 selected roots against the proposed p95 ≤ 1 ms gate.
- T0 records the baseline for T1.1. Use five matched test-enabled Release runs per side on the same machine and compare the no-prompt Compatible Local Copy route at identical Verify, staging and fixture settings. Apply the proposed 5% median throughput ceiling and record route counts, additional observation volume and bounded retention. Compare native and bridge to their own baselines.
- New staging selected by T1.2 is measured separately (staging bytes, extra I/O, queue high-water, cancellation latency), never compared as if it were the unchanged direct-final route.
- Report prompt wait time separately from engine time, including the time a task holds its transfer slot while waiting (I60 D-11).
- Preferences page and prompt input-to-visible p95 ≤ 50 ms after content is ready; no synchronous provider calls from page rendering or policy resolution.

## 11. Commands and environment

Start T0 with existing exact non-activating selectors. Run these from the matching repository
source with the current runner plan and the owner-authorized, marked test root:

```powershell
.\test.ps1 -Explain
.\Tools\Run-AllTests.ps1 -Suite FileOps -CaseFilter FileOps_ReviewRemediationContracts -NonInteractive -TestRoot X:\RedSalamander.Perf
.\Tools\Run-AllTests.ps1 -Suite FileOps -CaseFilter FileOps_RepeatDecisionContracts -NonInteractive -TestRoot X:\RedSalamander.Perf
.\Tools\Run-AllTests.ps1 -Suite FileOps -CaseFilter Phase7_DeleteItemsNestedRootsWake -NonInteractive -TestRoot X:\RedSalamander.Perf
```

For `FileOps_NotesMetadata`, use `.\test.ps1 -Suite FileOps -CaseFilter FileOps_NotesMetadata
-TestRoot X:\RedSalamander.Perf` and inspect its admission. For a desktop-required entry, run
the wrapper with `-Interactive` after agreement at the time, under the existing lease. The
canonical `Run-AllTests.ps1` switch `-NonInteractive` omits desktop-required entries. Record
pending interactive coverage as such, including any exact witness the no-desktop run omitted.

For new T0/T1.1 cases, register exact selectors and verify the runner plan selects them. Use
`.\test.ps1` for affected iteration. Evidence for the opener and for the changed binary records
which cases actually executed and their separate build and run receipts. Use
`-AllowAlternateVolumeTestRoot` when the selected fixture needs the configured `path.local.alternate`
resource. The switch uses the selected sandbox's manifest and authorizes no new root.

```powershell
.\test.ps1 -Mode PrePush
.\Tools\Run-AllTests.ps1 -Suite Full -ValidationMode Fresh -AllowAlternateVolumeTestRoot -TestRoot X:\RedSalamander.Perf
.\validate-specs.ps1
.\Tools\Test-Changelog.ps1 -Base origin/main
git diff --check
```

Use PrePush before pushing runtime changes and Fresh Full when the owning validation contract
requires it. Affected and focused family runs are scoped evidence. Follow the
[run-evidence contract](../../Testing/Testing_RunEvidence.md) for accepted receipts, live-provider
coverage and archiving.

Use only the existing marked, explicitly authorized `X:\RedSalamander.Perf` root
([AGENTS.md](../../../AGENTS.md)). The alternate volume comes from its `config\machine-resources.json`.
Check the actual filesystem and capabilities at run time. Dummy fixtures prove the tested
capability branch and carry their own route scope.

## 12. Authoritative specs and closeout

Update as each slice lands:

1. [UI_PreferencesDialog.md](../../UI/UI_PreferencesDialog.md) — Confirmation page, visible order, File Operations metadata policy and relocated mirror control (T1.3, T2.1).
2. [Core_Settings.md](../../Core/Core_Settings.md) and `Specs/SettingsStore.schema.json` — new keys, fallback, reload list (T1.3, T2.1, T3).
3. [FileSystem_FileOperations.md](../../FileSystem/FileSystem_FileOperations.md) — origin policy, policy-origin replacement and its receipt wording, hidden/system class, delete rows, metadata requirements, Copy consent and result truth (T0.6, T1, T2.2, T2.3).
4. [UI_FileOperationsPopup.md](../../UI/UI_FileOperationsPopup.md) — start surface and D-13 control, combined prompts, new result rows, space producer (T1.4, T2.2).
5. [UI_CommandMenuKeyboard.md](../../UI/UI_CommandMenuKeyboard.md) and [UI_FolderView.md](../../UI/UI_FolderView.md) — routine command behavior, ellipsis convention if a routine command opens a dialog, Delete wording (T0.6, T2.2).
6. `UI_FindFilesWindow.md`, `Core_CompareDirectories.md`, `UI_FolderWindow.md` — Find, Compare, exit, User Menu and navigation (T2.2, T3).
7. [Plugins_VirtualFileSystem.md](../../Plugins/Plugins_VirtualFileSystem.md) and `Plugins_PluginAPI.md` — metadata report scope, versioned producer contracts where needed and per-provider support (T1.1).
8. `docs/FileOperations.md` — user-facing Delete, collision default and metadata policy.
9. [Testing_SelfTests.md](../../Testing/Testing_SelfTests.md), [Testing_PerformanceValidation.md](../../Testing/Testing_PerformanceValidation.md) and the consistency ledger.

Out of scope: archive write-back and update, NTFS compression and encryption commands, a general Always on Top command, email or two-file comparison tools, Compare timestamp semantics, exact ACL cloning or backup mode, new provider routes, Shell Copy/Move, history, collected collisions (I64), undo (I63 D-15) and whole-batch rollback.

Closeout: each track closes its own checklist with evidence linked here. Move this plan to Done after T0, T1, T2 and T3 close or the owner assigns unfinished scope to a named WIP owner. Update the WIP index and H3 routing, and add the exact Done-path admission with its focused positive and neighbor-negative guard ([Specs/README.md](../../README.md)).

## 13. Completion and stop conditions

Complete when:

- [ ] T0 evidence is recorded and the two spec corrections have landed.
- [ ] Typed metadata results preserve observed scope and feature evidence. The Local native/bridge parity test passes with exact child correlation. Other routes expose their actual coverage. Any required sensitive-loss decision precedes the affected publication, and result presentation retains the independent publication, verification and source facts.
- [ ] Decisions A–E are recorded, and every live row has a consumer and passing behavior coverage, with no inert settings.
- [ ] Every origin resolves through one policy; automatic replacement keeps exact authority; mandatory decisions remain.
- [ ] Performance evidence meets section 10, the required qualification for each slice passed, and specs, schema and resources agree.
- [ ] Deferred rows have a named WIP owner and are not claimed delivered.

Stop only the affected slice and report the concrete issue if a route cannot deliver exact conflict, publication or metadata evidence; if a safe action set cannot express the proposed automatic action; if a live row would need a deferred capability; or if an owner decision this slice depends on is unrecorded. Never improvise a path-based destructive fallback, silently weaken strict policy, ship a dead control or relabel an indeterminate outcome. Unrelated tracks continue while one is blocked.

The re-scope used source at `4d7ab8f52`. The December 6 amendment uses source at `a5a39f83a` and records a static review. T0 owns the new executable characterization and performance baseline.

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
