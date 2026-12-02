# I68 File Operations collision policies and practical permanent delete

**ACTIVE · planned 2 December 2026 at `02e1f8973`**

This is a **non-normative implementation plan**. Current normative behavior lives in the domain contracts ([File Operations](../../FileSystem/FileSystem_FileOperations.md), [File Operations popup](../../UI/UI_FileOperationsPopup.md), and [virtual filesystem ABI](../../Plugins/Plugins_VirtualFileSystem.md)); this plan owns sequencing, owner decisions, acceptance scenarios, and verification until implementation and closeout complete.

Before coding any slice, run the drift check from the repository root:

```powershell
git log --oneline 02e1f8973..HEAD
git diff --stat 02e1f8973..HEAD -- RedSalamander Common Plugins Specs docs Tools Tests
git status --short
```

## 1. Problem statement and outcomes

Two over-conservative rules in File Operations break ordinary user workflows across drives, SMB/NAS shares, and remote storage:

1. **Over-broad cross-root withholding of `Delete source`.** Audit remediation `BUG-09` (`localCrossRootDistinctnessUnproved`) protects against overlapping views of one Local file. It also withholds `Delete source` for genuinely distinct files on separate native volumes. Identity-less and non-Local sources need route-specific qualification, and `Apply to all` on `Delete source` only covers same-size-and-date pairs today.
2. **Over-strict SMB/NAS "delete by name" verification and stale error reporting.** On SMB/NAS shares without `FileIdInfo`, Permanent Delete (`Shift+Del`) and Recycle-unavailable escalation double-enumerated and BLAKE3-hashed entire directory trees, forced a multi-sentence `"Permanent delete by name"` / `"Delete by name"` prompt, and aborted with `ERROR_REVISION_MISMATCH` (`0x8007051A`) on benign `GetFileInformationByHandle` metadata drift (or `.rs_tmp_` files). Furthermore, `executeRecycleEscalation` failed to store `checkHr` on early refusals, causing `task.result` to surface a stale `0x80070032` (`ERROR_NOT_SUPPORTED`) from the initial Recycle attempt instead of the real failure.

When `I68` is complete:

- `Delete source` works across proven distinct locations while retaining the BUG-09 alias guard. Collision rules compare size and last-write date for files that collide by name. The timestamp tolerance remains two seconds.
- Eligible Move file collisions (both Managed Move and same-disk Native Move) expose `Delete source` directly. `Apply to all` can repeat it across different sizes and dates. The grouped `More...` menu offers only the conditional task-wide rules that match the current pair.
- Permanent Delete and Recycle escalation use plain **Permanently delete** wording. Proven Recycle Bin unavailability asks once per qualified source location per task. The identity-less path route checks the selected kind at deletion without full-tree preflight hashing. `task.result` carries the escalation outcome and its own mutation truth.

## 2. Ownership and coordination

- **Owning specs.** [File Operations](../../FileSystem/FileSystem_FileOperations.md) owns eligibility, consent and mutation truth. [File Operations popup](../../UI/UI_FileOperationsPopup.md) owns the cards and result wording. The [virtual filesystem ABI](../../Plugins/Plugins_VirtualFileSystem.md) owns provider authority and capability. [Performance Validation](../../Testing/Testing_PerformanceValidation.md) owns the regression and measurement requirements.
- **Transferred `I64` scope.** `I68` owns `R-D1`, `RB5` and `RB6` from [I64](FileOperations_CollectedCollisionsAndResiduals_2026-11-11.md). For `RB6`, qualify `Delete source` on eligible non-Local Managed routes and implement `Delete source` (with `Apply to all` and conditional `Delete source` rules) on eligible same-disk Native Move regular-file collisions. `I64` retains collected collisions (slice G) and its other residuals. [I18](UI_ConfirmationPreferencesAndOperationOutcomes_2026-09-08.md) retains start-confirmation preferences and metadata-outcome policy.
- **Shared files:** Coordinate edits in `FolderWindow.FileOperations.State.cpp`, `FolderWindow.FileOperations.Popup.cpp`, and `FolderWindow.FileOperationsInternal.h` against `I60`, `I64`, and `I67`. Keep `_queueOrderKey` untouched.

## 3. Decisions revised 2026-12-02

- **D-1 Prove destructive distinctness.**
  - On the same qualified Local root, keep comparable `IsSameObject` checks and the controlled same-root sharing probe where identity is unsupported. Exact same paths, hard links and known aliases block `Delete source`.
  - Across roots or providers, require independently verified distinct native volumes, comparable identities in a provider-qualified shared identity domain, or another qualified proof that the paths cannot alias. A different `rootId` or a negative comparison between unrelated ID namespaces leaves the pair unproved. Use the same rule for identity-less Managed Move cleanup after replacement.
  - For example, a NAS can export one photos folder as both `\\nas\photos` and `\\nas\backup-view`. `\\nas\photos\trip.jpg` and `\\nas\backup-view\trip.jpg` then name the same directory entry. Deleting the source would make `trip.jpg` disappear from both views. Two independently verified native volumes mounted at `C:\` and `D:\` can establish distinctness.
- **D-2 Offer and resolve contextual rules.**
  - `More...` groups the matching rules by intent. Replace offers `Replace all older` (incoming newer) and `Replace all smaller` (incoming larger). Skip offers `Skip all with the same size and date`. Delete source offers `Delete source for all with the same size and date`, `Delete source for all older` (source older) and `Delete source for all smaller` (source smaller).
  - A conditional rule applies task-wide regardless of the checkbox. It needs the facts it tests and the action must be eligible for that pair. Conditional rules exclude read-only occupants, links, folders, type mismatches and the existing equal-size one-hour DST class.
  - Evaluate all applicable rules before the cached checkbox answer. If they disagree, show a fresh prompt even with an active cached answer. If they agree, execute once and credit the first matching rule in the fixed display order above. The two same-size-and-date rules replace one another without clearing the unconditional grant. Keep accepted decisions in Issues and derive the finished-card result from completed item outcomes.
- **D-3 Make `Delete source` direct on eligible Move collisions (Managed and Native).**
  - Use the direct button on regular-file collisions for both Managed Move and same-root Native Move (selected-root and directory-merge file collisions, including same-disk and eligible same-share SMB Native Move) when both items are regular files, the source has a qualified removal route, and D-1's distinctness rule proves the two files are distinct (with same-root Native Move taking D-1's same-root branch so hard-links and aliases stay blocked, and withholding on shares that do not enforce the sharing probe). Promote one extra rule before `Cancel` and show `More...` for two or more. `Cancel` stays rightmost, default and Escape.
  - Checked `Apply to all` repeats `Delete source` within its eligible collision scope regardless of size or date. Carry the displayed source's stable identity (where available) alongside the destination's through consent and recheck both source identity, destination distinctness, and regular-file kinds immediately before source removal (both after single-item consent and in repeat execution, including after any Recycle-unavailable consent). Note explicitly that Windows Shell Recycle still acts by pathname at mutation time, whereas bound permanent deletion operates on the verified handle. If any recheck fails, keep the source. Resolve the collision again when either the displayed source's or displayed destination's available identity or revision changed, or when the live facts no longer match the conditional choice. Show **Kept destination and removed source** only after confirmed removal.
  - **Native Move handoff and merge receipt aggregation:** Both selected-root Native Move and `RelocateChild` in `RenameMergeDirectory` carry the accepted `DiscardSource` decision for the exact pair (never conflating it with `Skip`), require a proved known non-commit from any attempted rename, and execute the host's source-removal logic once (including when a destination appears after preflight). Track child source removals independently from child destination relocations in `RenameMergeDirectory` and `FileOperationItemResultReducer`: an all-discard merge that empties and removes its source folder reports `PublicationState::NotPublished` and `SourceDisposition::Removed` (*kept destination and removed source*); a mixed merge (e.g. `a.txt` discarded and `b.txt` kept/failed) keeps `PublicationState::NotPublished` when no child relocated while marking committed source-removal work so committed or indeterminate merges are never replayed and confirmed removals are counted accurately.
- **D-4 Ask at the scope supported by the Recycle facts.**
  - Use **Permanently delete** in Delete and Move. Require a concrete provider signal in `Plugins/FileSystem` (not hardcoding `recycleOperation = true` on UNC/SMB shares) or a qualified location fact establishing that Recycle is unavailable before using the two-button question, while keeping fixed Recycle-capable volumes advertising Recycle available so oversized items use per-item escalation. The Shell can return `ERROR_NOT_SUPPORTED` for both an oversized item and a location without a bin.
  - For verified unavailability, `Permanently delete` and `Cancel` are the only buttons. One worker asks while the others wait, and an acceptance applies to eligible items of the same task and qualified **source** endpoint. Another source location requires its own consent. Cancel ends the task and wakes waiters.
  - When Recycle is supported or its location-level availability is uncertain, an eligible Recycle failure uses the per-item prompt. For Delete the choices are `Permanently delete`, `Skip`, `Permanently delete all remaining` when eligible, and `Cancel`. A Move `Delete source` refusal offers `Permanently delete`, `Keep source` and `Cancel`. An attempted Recycle may escalate only with a valid known non-commit and the original still present. Continue-on-error in Delete keeps its non-prompting behavior.
- **D-5 Check the selected kind at the destructive operation.**
  - Prefer bound `DeleteIfUnchanged` where binding works, then provider-stable `DeleteIfIdentity` where supported, including on S3 and Google Drive. A failed, missing or indeterminate bind or conditional check does not authorize a weaker route.
  - On an eligible path without stable identity, consent covers the live path of the selected kind, including the folder's current contents when recursive. Capture that kind before consent, including for every item eligible for a later scoped escalation. Reject a file that became a folder, a folder that became a link, and every other kind change before mutation. A missing item or unreadable kind also stops the attempt.
  - The provider checks the selected root's kind and each discovered child's observed kind on the same no-follow handle it uses for deletion or traversal, or enforces it in a provider-native conditional mutation. A separate host-side stat leaves a race. Keep the existing per-directory pins and same-host interlocks and delete only a selected link itself without following it. Skip pre- and post-consent subtree manifests on this route. Incidental SMB metadata drift and ordinary `.rs_tmp_` names do not fail it by themselves. Pack/Unpack cleanup and post-publication Managed Move retain their stronger authority.
- **D-6 Record escalation truth at the terminal outcome.**
  - Record the actual HRESULT and the valid non-commit facts when escalation is refused before mutation. Once permanent deletion is attempted, use that attempt's receipt. Preserve partial and indeterminate outcomes and their existing retry rules. Keep the original Recycle HRESULT as the problem that led to escalation.

## 4. Implementation slices

Start the independent D-6 fix and the D-4/D-5 provider work in Slice 4 before integrating the
affected source-removal routes in Slice 2.

### Slice 1 — Normative specs, WIP index, and localized resources

- [x] Create `I68` and index it in [WIP index](README.md).
- [x] Reconcile the owning specs and the `I64` transfer with the revised decisions. Record the provider and platform gates as pending.
- [ ] Add/update string IDs in [Resource.h](../../../RedSalamander/Resource.h), [RedSalamander.rc](../../../RedSalamander/RedSalamander.rc), and all four satellite `.rc` files (`cs-CZ`, `fr-FR`, `ja-JP`, `sk-SK`) using positional `{0}` placeholders (`IDS_FILEOPS_CONFLICT_BTN_REPLACE_SMALLER`, `IDS_FILEOPS_CONFLICT_BTN_DISCARD_SOURCE_SAME`, `IDS_FILEOPS_CONFLICT_BTN_DISCARD_SOURCE_OLDER`, `IDS_FILEOPS_CONFLICT_BTN_DISCARD_SOURCE_SMALLER`, unified no-Recycle-Bin / permanent-delete strings, and finished-card summary strings).
- [ ] Update the existing `IDS_FILEOPS_CONFLICT_MOVE_SOURCE_NO_RECYCLE_BIN` question and `IDS_FILEOPS_RESULT_ALREADY_THERE_SOURCE_REMOVED` summary in the base and all four satellite resources. Align the related notes and counts with the selected source scope and the confirmed result.

### Slice 2 — Destructive distinctness and Move `Delete source` (Managed and Native)

- [ ] Update `localCrossRootDistinctnessUnproved`, `SourceAndDestinationAreDistinctFiles`, and the displayed source/destination identity revalidation in [State.cpp](../../../RedSalamander/FolderWindow.FileOperations.State.cpp). Preserve same-root controls and require positive distinctness evidence on both destructive call sites. Prove a safe cross-volume route and preserve the BUG-09 alias refusal. Carry displayed source identity through consent and recheck it alongside destination identity before removal (noting pathname-only Shell Recycle vs bound permanent delete).
- [ ] Update `offerDiscardSource` and the execution gate for eligible Managed sources after the relevant Slice 4 provider qualifier is ready. Inventory the actual provider/profile combinations and record each qualified route or the reason it is ineligible. A writable or native-Move-capable provider still needs an admitted Managed route and a qualified removal route. Document and test the limits for Copy-only routes as part of `RB6`.
- [ ] Update `RemoveSourceWithoutRecycleBin` for the scoped D-4 grant and D-5 authority chain. Recheck the live collision, displayed source identity, and distinctness after consent and before source removal.
- [ ] Update [ConflictBroker.cpp](../../../RedSalamander/FileOperationsConflictBroker.cpp), `IsCachedConflictDecisionEligible` and the popup's checkbox help for the D-3 repeat scope.
- [ ] Implement `Delete source` (direct button, `Apply to all`, conditional `Delete source` rules, and Recycle / Recycle-unavailable consent) on same-root Native Move regular-file collisions (selected-root Native Move, `RelocateChild` in `RenameMergeDirectory`, and eligible same-share SMB Native Move under D-1's same-root branch). Carry the exact-pair `DiscardSource` handoff from `State.cpp:10624` / `:22549`, require a known non-commit from any attempted rename, handle a destination appearing after preflight, and separate source-removal commits from destination publication in `RenameMergeDirectory` (`State.cpp:27455`) and `FileOperationItemResultReducer` (`FileOperationItemResultReducer.h:113`) for all-discard, mixed, and indeterminate merges to close `RB6`.

### Slice 3 — Extended conditional bulk policies and grouped `More ▾` UI

- [ ] Extend `ConflictAction`, `ConflictArbiter` policy grants, and outcome attribution in [FileOperationsInternal.h](../../../RedSalamander/FolderWindow.FileOperationsInternal.h). Verify the maximum simultaneous action count against every consumer before changing prompt storage.
- [ ] Update `BuildConflictActionPolicy`, `FinalizePresentation`, `LoadConflictPolicyGrantLocked`, `ConflictPolicyItemAction`, and `GrantConflictPolicyLocked` in [State.cpp](../../../RedSalamander/FolderWindow.FileOperations.State.cpp):
  - Make `DiscardSource` a direct primary button on eligible Move collisions.
  - Populate matching conditional rules (`ReplaceOlder`, `ReplaceSmaller`, `SkipSameSizeAndDate`, `DiscardSourceSameSizeAndDate`, `DiscardSourceOlder`, `DiscardSourceSmaller`).
  - Distinguish no matching policy from conflicting policies so a cached answer cannot mask disagreement. Use the fixed attribution order for agreement. Apply mutual exclusion only to the two same-size-and-date policy grants.
- [ ] Wire labels, grouped menu separators, Issues decisions and terminal Result counts across [PromptText.cpp](../../../RedSalamander/FolderWindow.FileOperations.PromptText.cpp), [State.Diagnostics.cpp](../../../RedSalamander/FolderWindow.FileOperations.State.Diagnostics.cpp), [Popup.cpp](../../../RedSalamander/FolderWindow.FileOperations.Popup.cpp), and [DecisionMirror.cpp](../../../RedSalamander/FolderWindow.FileOperations.DecisionMirror.cpp). Verify command mapping and keyboard/UIA order on both prompt surfaces.

### Slice 4 — Practical SMB/NAS Permanent Delete and stale `task.result` fix

- [ ] Land the independent D-6 status and receipt fix in `executeRecycleEscalation` and the item reducer, including early exits in both executors.
- [ ] Implement and qualify the D-4 provider signal in `Plugins/FileSystem` for verified Recycle unavailability on bin-less locations (such as raw UNC/SMB shares) and the source-scope grant before enabling the two-button prompt. Keep fixed Recycle-capable volumes reporting Recycle available, and keep per-item escalation and the original Recycle receipt available for failures whose cause is uncertain.
- [ ] Qualify the D-5 provider operation before changing host routing. Establish how the expected kind reaches the mutating handle or provider operation. The existing `DeleteItem` signature alone carries no expected kind. Reuse Local's no-follow delete traversal with its retained handles and verify the check on the recursive root that is actually traversed. Record per-profile support for remote paths and keep the `DeleteIfIdentity` routes. Reconcile any provider contract changes with [FileSystem.h](../../../Common/PlugInterfaces/FileSystem.h).
- [ ] Apply the unified prompt language and the scoped consent in [State.cpp](../../../RedSalamander/FolderWindow.FileOperations.State.cpp), [PromptText.cpp](../../../RedSalamander/FolderWindow.FileOperations.PromptText.cpp), and [State.Diagnostics.cpp](../../../RedSalamander/FolderWindow.FileOperations.State.Diagnostics.cpp). Keep `RefuseByNameRootHeldByAnotherTask` and `GuardLiveOutputBeforeInvalidation` effective on path-based deletion.

### Slice 5 — Tests, performance evidence, docs, and closeout

- [ ] Update and add native tests for the shipped entry points.
  - Preserve the same-volume hard-link and BUG-09 overlapping-view controls, including unsupported/namespace-relative IDs and post-replacement source retention. Exercise a qualified disjoint-volume positive case, an eligible identity-less pair and each qualified non-Local Managed profile. Verify same-root Native Move `Delete source` end-to-end (distinct files keep destination and remove source; same-disk hard-link alias withholds `Delete source`; same-share SMB Native Move uses D-1's same-root sharing probe and withholds when sharing is unenforced; destination appearing after preflight; conditional `Delete source` rules and `Apply to all` work on Native Move; all-discard, mixed, and indeterminate `RenameMergeDirectory` merges keep `PublicationState::NotPublished`, prevent replay, keep existing destinations untouched, and count removals accurately). Test both a destination swap and a **source swap** (and destination removal) while a `Delete source` prompt waits.
  - Cover `Apply to all` across different sizes and dates, exact scope and exclusions, all six conditional rules, same-action attribution, mutually exclusive rules, and disagreement with a cached direct answer. Distinguish successful removal from a policy decision followed by refusal. Exercise zero, one and two extra actions in the popup and mirror at long-label locales and relevant DPI.
  - Cover a known bin-less location, an oversized item and an unknown location, multiple source scopes, concurrent workers, Cancel, and valid and invalid Recycle receipts. Exercise both Delete executors and the Move consent route, plus a **live ordinary `Del` test on the SMB fixture** verifying the single two-button prompt alongside the `Shift+Del` Permanent Delete NAS fixture.
  - Cover identity-less delete with metadata-only drift, a same-kind pathname replacement, a selected file replaced by a folder, a folder replaced by a junction, a new descendant, and a discovered child whose kind changes before mutation. Assert the exact surviving objects, non-traversal, same-host guards, bound/conditional identity checks and archive-cleanup exclusions. Verify `task.result` for early refusal, cancellation, partial deletion and unknown outcome after mutation.
- [ ] Update [docs/FileOperations.md](../../../docs/FileOperations.md) once implementation lands so user documentation matches shipped behavior.
- [ ] Capture paired Release timing on comparable SMB folder trees and on Native Move. For SMB, measure time to visible consent and acceptance to terminal result separately, record traversal/manifest work, and verify surviving/deleted items. For Native Move, pair a collision-heavy Native Move with an active policy against a non-colliding Native Move control to verify zero added identity-probe work on ordinary renames. Retain evidence under `Measurements/TestRuns/` with archives under `Specs/TestRuns/`.

## 5. Verification

- Spec & governance checks:
  - `.\Tools\Get-SpecInventory.ps1 -FailOnFindings -NoReports`
  - `.\Tools\Test-Changelog.ps1`
  - `Invoke-Pester .\Tools\Tests\SpecInformationArchitecture.Tests.ps1 -PassThru`
  - `Invoke-Pester .\Tools\Tests\ResourceLocalizationContracts.Tests.ps1 -PassThru`
- Native build & tests (once Slices 2–4 land):
  - `.\test.ps1 -Explain` followed by affected native suites across x64 Debug, Release, and ASan Debug (plus ARM64 builds per repository policy).
  - Run `Delete_NasFileIdInfoUnsupportedByName` (updated case) against `REDSALAMANDER_SELFTEST_SMB_ROOT`.

## 6. Done criteria and STOP conditions

- **Done criteria.** Complete all slices, reconcile the code and [NormativeConsistency.json](../../NormativeConsistency.json) with the owning specs and [docs/FileOperations.md](../../../docs/FileOperations.md), and record the required native, localization, provider and SMB evidence. Close the transferred `I64` items only once their stated coverage and limits are verified. Move `I68` to `Specs/Plans/Done/` with the Done index and protected-history admission.
- **STOP conditions:**
  - Keep the source when destructive distinctness cannot be proved. Refuse kind changes at the provider boundary and preserve no-follow traversal and stronger available authority.
  - Stop and ask the owner if any UI shortcut or `More ▾` menu layout breaks existing popup card height/accessibility invariants or requires a `DxUi` pin change.
  - Do not mark `I68` Done until C++ implementation, localization parity, native x64 Debug/Release/ASan runs, and SMB verification have all run and passed.
