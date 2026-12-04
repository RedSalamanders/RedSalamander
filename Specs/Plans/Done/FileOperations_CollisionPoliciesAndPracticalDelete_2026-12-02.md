# I68 File Operations collision policies and practical permanent delete

**DONE · six slices merged · File Operations qualification recorded in section 8**

This record preserves the starting behavior, owner decisions and delivery evidence. The domain
specifications in section 2 describe the shipped behavior.

Before implementation, refresh the integration reference and check the changes against the
reviewed base. Resolve drift in the named functions and tests before editing them.

```powershell
git fetch origin
git log --oneline 7e0f0a146..origin/main
git diff --stat 7e0f0a146..origin/main -- RedSalamander Common Plugins Specs docs Tools Tests
git status --short --branch
```

## 1. Starting behavior and proposed outcomes

- `Delete source` is a Managed Move choice on a qualified Local source. The shipped repeat
  grant requires the same size and date. BUG-09 withholds destructive distinctness across
  differing Local roots, including genuinely distinct native volumes. I68 proposes direct
  placement, qualified cross-root and non-Local Managed coverage, and same-root Native Move
  coverage for selected files and directory-merge children, including eligible same-share SMB.
- Identity-less Local Permanent Delete and guarded Recycle escalation use the I35 corroboration
  route, including the bounded subtree manifest for folders. The route can refuse on a changed
  observation with `ERROR_REVISION_MISMATCH`. The reported failure has no retained run linked
  here. Reproduce it, link the run, and identify the changed fields or tree entries. Metadata
  drift, new descendants and active operation artifacts are different cases. I68 proposes
  simpler consent and a faster qualified delete.
- Early refusals in `executeRecycleEscalation` can leave the initial Recycle HRESULT in
  `task.result`. D-6 corrects this independently of consent wording or delete authority.

## 2. Ownership

- [File Operations](../../FileSystem/FileSystem_FileOperations.md) owns eligibility, authority,
  interlocks and typed outcomes. [File Operations popup](../../UI/UI_FileOperationsPopup.md)
  owns consent and result presentation. [End-user guidance](../../../docs/FileOperations.md)
  follows the implemented behavior.
- [Virtual filesystem](../../Plugins/Plugins_VirtualFileSystem.md) owns provider route
  semantics. [Plugin API](../../Plugins/Plugins_PluginAPI.md) owns ABI compatibility. The
  [public filesystem header](../../../Common/PlugInterfaces/FileSystem.h) owns the compiled
  interface. [Curl provider behavior](../../FileSystem/FileSystem_FtpSftpScp.md) owns its
  pathname delete contract.
- [Self-tests](../../Testing/Testing_SelfTests.md),
  [Performance Validation](../../Testing/Testing_PerformanceValidation.md) and
  [Run Evidence](../../Testing/Testing_RunEvidence.md) own qualification and evidence.
- I68 owns [I64](../WIP/FileOperations_CollectedCollisionsAndResiduals_2026-11-11.md) items `R-D1`,
  `RB5` and `RB6`. I64 retains collected collisions and uses the active collision eligibility
  rules for G2.4. [I18](../WIP/UI_ConfirmationPreferencesAndOperationOutcomes_2026-09-08.md) retains
  start-confirmation preferences and metadata policy. Coordinate shared File Operations files
  with I60, I64 and I67. Preserve `_queueOrderKey` as the ordering key.

## 3. Owner decisions

### D-3 Scope of repeating Delete source

**Resolved 4 December 2026.** Continue with the shipped repeat limit in I63 D-5. Direct
Delete source can answer one eligible pair. Repeating consent covers same-size-and-date pairs,
including the task-wide choice of that name. Each later pair still needs applicable facts and a
qualified removal route. Older, smaller and unrestricted source-deletion grants are outside this
scope. The engine compares metadata within its two-second timestamp tolerance.

### D-5 Scope of consent on a path without stable identity

**DECIDED 4 December 2026. Preserve expected facts and selected membership.** The card
continues to cover the selected item and the entries it listed. Observed metadata drift,
same-kind replacement with different corroboration, and a new descendant still require a
fresh selection and consent. The required file-to-folder veto applies at the deleting operation. Keep the selected root
and each observed descendant within their recorded kinds. A real folder that became a link
is refused, and a selected link is removed as a leaf.

| Option | Effect and cost |
|---|---|
| Preserve expected facts and selected membership | Retain the corroborated route while qualifying any cheaper witness. For regular files, measure whether reliable size, last-write or other facts can be checked on the deleting handle without a tree walk. Preserving selected membership for folders requires its own evidence. |
| Approve same-kind live-path consent | The proposed route may delete a same-kind replacement at the selected name and descendants added before recursive traversal discovers them. The card explicitly covers the current file at the path or the folder's current contents. This can remove the subtree manifests and their repeated enumeration. |

The owned live SMB baseline reproduced `0x8007051A` at
`delete.confirmation.identityChanged` for four controlled changes. A timestamp-only edit
changed last-write. Same-kind reuse changed last-write, creation and file index. An
added `.rs_tmp_` entry changed last-write, the manifest and membership. A file-to-folder
replacement changed kind and the associated root and tree facts. Every affected item
survived. The original report did not record its differing fields.

[D-5 validation evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-04_005058_i68_d5_corroborated_smb_delete/README.md) records the live
baseline, candidate timings and matched samples, type changes, archive interlock and
SMB Recycle regression.

## 4. Proposed behavior

### D-6 Recycle escalation result

In `executeRecycleEscalation`, pair the actual terminal HRESULT with the corresponding
mutation evidence. A refusal before a permanent-delete attempt records the refusal status
and retains any valid Recycle mutation evidence. Once a delete is attempted, use that
attempt's receipt. Missing, malformed or contradictory receipts stay indeterminate.
Preserve partial or indeterminate results and their retry restrictions. Keep the first
Recycle HRESULT as the diagnostic reason for escalation. Apply this to both executors.

**Implemented locally on 3 December 2026.** The base was `b2704790b` with CI engine `d8ace293`.
Both executors publish the terminal HRESULT and its receipt together. A permanent-delete
attempt replaces the Recycle receipt. The per-item failure trace also uses the terminal status.

The test-enabled x64 Release build passed with zero warnings and zero errors.
`test.ps1 -Suite FileOps -CaseFilter FileOps_ReviewRemediationContracts -Configuration Release -Platform x64 -BaseRef HEAD`
passed all 12 D-6 scenarios in the per-item and BulkItems executors. The containing run
reported 3 passed and 0 failed or skipped. The focused run is
`20261203T181723Z-37712-59cc3eee5960457ba24a40cd0fdb26e9`. Wider qualification follows section 7.

The first build refusal is archived as `20261203T175154Z-57508-a7bd9bc647604b369e3e5e973f5b0cfd`.
Earlier assertion failures are retained as `20261203T175949Z-8944-a48bface94244a43b1756439c4edf1b7`
and `20261203T180813Z-19200-1b2815bc2d2b40f38d7dc66b0e0061c7`. The Cancel case had already
matched the HRESULT and receipt. The fixture now enables technical Info for the test,
asserts the result in the diagnostic log, and restores the original setting.

### D-4 Recycle availability and consent scope

**Implemented, 3 December 2026.** The Local provider publishes the Windows File Explorer
`NoRecycleFiles` policy for SMB Delete admission. A guarded attempt preserves the Shell's
explicit `COPYENGINE_E_RECYCLE_BIN_NOT_FOUND` with the item's non-commit receipt. The host
uses the source endpoint's plugin, instance, profile and root for the resulting two-action
grant in Delete and Move. Item-specific errors and generic guard refusals retain per-item
escalation. The existing bound and corroborated-by-name checks own each later mutation.

A read-only `SHQueryRecycleBinW` check returned `ERROR_PATH_NOT_FOUND` on the registered SMB
root and `S_OK` on the marked Local root. The inconclusive SMB result leaves admission on the
guarded route. The registered host has no enabled `NoRecycleFiles` policy.
The focused witness uses the real share and substitutes the explicit policy signal and the
late Shell status at the test boundary, without changing Windows policy. Redirected Recycle
and a genuinely oversized Shell item still need live qualification. The oversized control
uses `COPYENGINE_E_RECYCLE_SIZE_TOO_BIG`. The Czech, French, Japanese and Slovak strings pass
the resource contracts and await language review.

Focused x64 Release checks passed on the registered share. Both Delete executors asked separately
for Local and SMB, then reused the SMB grant for the second file. Move coverage exercised parallel
grant reuse, separate oversized-item decisions and cancellation.
[D-4 validation evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-03_204731_i68_d4_smb_recycle_consent/README.md).

- First qualify a signal from the Local filesystem provider or a verified location fact
  for Recycle unavailability on the source endpoint. A drive class or generic
  `ERROR_NOT_SUPPORTED` alone cannot distinguish a bin-less location from an oversized
  item. Preserve the existing guarded and per-item routes on endpoints where the
  qualification cannot distinguish them.
- As part of that qualification, evaluate a read-only Shell query such as `SHQueryRecycleBinW`
  for the resolved source volume. Compare a bin-less SMB share, a redirected folder with
  working Recycle, and a Recycle-capable volume with an oversized item. Require evidence
  that any signal describes availability on the selected endpoint before publishing it.
- With availability known **at admission**, an eligible ordinary `Del` request can enter
  the initial Permanent Delete route. Preserve its explicit permanent subset and
  accompanying Recycle count. This confirmation covers its selected Permanent plans.
- After an attempted Recycle, require a valid known non-commit with the original still
  present. For verified unavailability, use **Permanently delete** and **Cancel** once per
  task and qualified source endpoint. Cache that grant only for its plugin, instance,
  profile and root. Move's qualified bin-less source uses this same source-scope grant.
  A worker asks once while the others wait. Cancel ends the task and releases the waiters.
- An eligible per-item failure on a capable or uncertain location retains **Permanently
  delete**, **Skip**, **Permanently delete all remaining** for eligible multi-item Deletes,
  and **Cancel**. The per-item Move variant uses **Keep source**. Keep the existing
  Continue-on-error behavior for attempted Recycle failures. Both prompt routes keep Cancel
  rightmost, default and Escape.
- Choose where to carry the provider signal and verify its consumers. `recycleOperation`
  currently affects `ResolveDeleteMode`. Using it to admit Permanent Delete exercises the
  initial confirmation. Prove a late source-scoped grant through an explicit escalation
  witness, including which endpoint it covers.

### D-5 Provider operation

Prefer bound `DeleteIfUnchanged`, then provider-stable `DeleteIfIdentity` when supported.
A route declared unsupported before mutation can use its separately qualified fallback.
A failed exact check, missing receipt or indeterminate outcome stops the attempt. Capture the
selected root's kind before consent, and before any Recycle attempt that can escalate.
Record the kind of each descendant when traversal discovers it. Check the expected kind on
the actual no-follow deletion or traversal handle, or in a provider-native conditional
mutation. A kind change yields `ERROR_REVISION_MISMATCH` for the affected entry. Missing
items and unreadable kinds also stop the attempt. Preserve any committed sibling work.
Keep the retained parent handles, `RefuseByNameRootHeldByAnotherTask`,
`GuardLiveOutputBeforeInvalidation`, no-follow link handling and Possible leftover disclosure.

The current `IFileSystemIdentityDelete` operation carries kind, expected facts and,
for folders, selected membership. Its existing handle and receipt semantics cover this
decision. The Local provider uses the matched facts sample from the no-follow deleting
handle for root progress and type handling. A regular file needs one such sample and
no tree walk. ABI and capability discovery use the existing interface.

| Provider route | Authority and fallback |
|---|---|
| Local and SMB with stable binding | Bound exact authority. Qualify the actual Windows handle lifecycle. |
| Local SMB without stable binding | Use the I35 corroborated route and its no-follow deleting handle. Check the pinned membership and each descendant's expected facts. |
| S3 and Google Drive | Preserve their provider-stable conditional identity routes. |
| FTP, SFTP and SCP | Continue their shipped C10 behavior. A future change to consent requires its own protocol-specific kind and traversal evidence. |
| Microsoft Drive, MTP and archives | Use the actual advertised delete capabilities and current restrictions. A writable profile alone grants neither permanent delete nor Managed source removal. |

Pack/Unpack cleanup and automatic post-publication Managed Move retain their stronger
requirements. Corroborated folder deletion retains its pinned manifest through preflight,
consent and provider execution.

### D-1 Destructive distinctness

The host proof is implemented for Managed Move and the existing post-replacement identityless
cleanup. The cross-root native proof reads the NT volume device from each opened regular file.
Mixed Local/SMB, different SMB roots and non-Local pairs without an independent qualification
withhold destructive source removal. D-3 uses the same proof at Native collisions.

[D-1 validation evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-03_233900_i68_d1_distinctness/README.md)
records the x64 Release baseline and candidate cases, real disjoint volumes, same-share SMB
sharing and the negative controls. Physical cross-export qualification still requires an owned
pair and independent evidence.

| Pair | Required proof and outcome |
|---|---|
| Same qualified Local root, including eligible same-share SMB | Withhold for identical paths, hard links and known aliases. Compare bound identities in the same qualified domain. If identity is Unsupported, use the controlled same-root sharing probe with its second-open negative control and withhold when sharing is unenforced or inconclusive. |
| Distinct native volumes | Verify the two opened regular files resolve to distinct native volume devices via `GetFinalPathNameByHandleW`. Treat drive letters, lexical root fallbacks, `subst` and mount spellings as addresses. |
| Differing SMB roots, Local to SMB, or SMB to Local | Require a qualified shared identity domain or independent proof of distinctness. Qualify actual supported pairs and record withheld combinations. |
| Non-Local Managed source | Require admitted Managed Move, a qualified removal route, and comparable identity or other positive distinctness evidence. Copy-only keeps its source. |

Two NAS exports can expose the same directory entry under `\\nas\photos\trip.jpg` and
`\\nas\backup-view\trip.jpg`. Different opaque roots or negative comparisons of unrelated IDs
leave the pair unproved. Preserve the BUG-09 alias refusal in both `Delete source` admission
and identity-less Managed Move cleanup after replacement. Retain the bounded sharing retry
and measure the additional identity or sharing probes on eligible collisions.

### D-2 Contextual rules

The host broker evaluates the four listed same-facts or replacement rules. Direct Delete source
stays after Skip. Both prompt surfaces use the same action placements and group boundaries.
Issues counts accepted rule applications. The finished card uses terminal outcomes. The two
new labels have satellite text for Czech, French, Japanese and Slovak pending human review.

[D-2 validation evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-04_004747_i68_d2_contextual_policies/README.md) records the focused
x64 Release runs, Issues and terminal counts, source contracts and remaining desktop and
profile qualification.

In display order, the Replace group offers `Replace all older` (incoming newer) and `Replace
all smaller` (incoming larger). Skip offers `Skip all with the same size and date`. The Move
group offers `Delete source for all with the same size and date`. The proposed `Delete
source for all older` (source older) and `Delete source for all smaller` (source smaller)
require D-3 approval.

A conditional rule applies task-wide independent of the checkbox. Require its particular
facts and the underlying item action. Exclude read-only occupants, links, folders, type
mismatches and the existing equal-size one-hour DST class. Keep the two-second tolerance.
Promote one additional action before Cancel. Use grouped `More...` for two or more.

Evaluate all applicable rules before a direct cached answer. For agreement, apply once
and credit the first match in display order. For disagreement, show a fresh prompt that
bypasses the direct cache. Resolve that pair once from the visible answer. A one-item
answer or ordinary checkbox choice leaves the two rules active, so a later disagreement
on another pair can ask again. The two same-size-and-date rules replace one another
without clearing the separately scoped direct grant. Keep accepted
applications in Issues, and count confirmed terminal outcomes once on the finished card.

### D-3 Move collision and source-removal handoff

The Native selected-root and merge paths carry the accepted pair through the known non-commit
receipt and use the same removal code as Managed Move. A changed pair is kept through the existing
skip result. A new task has to collect new consent. A Local revision includes change time.
The owned revision fixture writes new bytes to the same file ID and restores the displayed
size and date. The replacement and missing-destination controls exercise the same veto
with an armed checkbox choice.

[D-3 validation evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-04_011700_i68_d3_native_move/README.md) records the
Native receipt outcomes, retained-source controls, live same-share corroboration and
matched probe counts for the noncolliding Native legs.

- Place the direct `Delete source` action after Skip on eligible Managed and same-root
  Native file collisions. Include eligible same-share SMB and both selected-root and
  directory-merge Native paths. Use D-1 for each pair. Preserve eligibility for the direct
  action on a read-only destination and its separate repeat scope. Keep conditional rules
  restricted as above.
- Carry both displayed identities and revisions where available through consent. Recheck
  regular-file kinds, identity and distinctness immediately before removal, including
  after Recycle escalation consent. When a comparable identity or revision changes,
  invalidate that pair's decision and keep the source. Do the same when live facts no
  longer satisfy a conditional decision. If the task re-presents the pair, require a
  visible answer that bypasses its conditional and checkbox grants. Preserve unrelated
  grants. Shell Recycle acts by pathname, with its receipt reduced separately. Bound
  permanent deletion consumes the held authority.
- On Native Move, carry the exact accepted pair out of the selected-root executor or
  `RelocateChild` in `RenameMergeDirectory`. Consume it once after a proved non-commit from
  any attempted rename. Cover a destination appearing after preflight. Use the same host
  removal path for explicit and eligible repeated choices.
- Aggregate committed and indeterminate source removals independently of publication.
  Preserve the selected source directory when a child is kept. Remove an emptied source
  directory through the existing guarded cleanup. Prevent replay of committed or uncertain
  work. The result **Kept destination and removed source** requires confirmed removal.

## 5. Implementation order

1. **D-6 independently.** Implemented shared status and receipt storage in
   `executeRecycleEscalation`. The focused x64 Release run above covers the per-item and
   BulkItems executors.
2. **SMB Delete.** D-4 defines the explicit provider signals and implements initial and
   late consent. D-5 retains expected facts and selected membership. The live SMB baseline
   reproduces drift refusals, and the candidate covers the actual provider consent,
   the no-follow deletion handle and the descendant kind check.
3. **Move and collision policy.** The largest slice spans provider proof, two Native paths,
   policy evaluation and presentation. Qualify D-1's proof and provider matrix. Add the Native
   handoff and independent receipt reduction in [State.cpp](../../../RedSalamander/FolderWindow.FileOperations.State.cpp)
   and the [item result reducer](../../../RedSalamander/FileOperationItemResultReducer.h)
   and update the [conflict broker](../../../RedSalamander/FileOperationsConflictBroker.cpp).
   Implement D-2's arbitration and the D-3 scope the owner approves. Check the maximum
   simultaneous actions against `ConflictPromptState::kMaxActions`, the command mapping
   and both prompt surfaces before changing storage.
4. **Presentation and closeout for each slice.** Update the owning specs with the behavior
   that lands. Cover popup, decision mirror, Issues and typed counts. Reuse existing
   `IDS_FILEOPS_CONFLICT_MOVE_SOURCE_NO_RECYCLE_BIN` and
   `IDS_FILEOPS_RESULT_ALREADY_THERE_SOURCE_REMOVED` where appropriate. Check free IDs in
   [Resource.h](../../../RedSalamander/Resource.h) before allocating labels for enabled
   rules. Update the base and four satellites with positional placeholders. Mark machine
   translations unreviewed until reviewed, and update the end-user guide with the shipped
   behavior.

## 6. Acceptance

| Case | Expected witness |
|---|---|
| 1. Recycle escalation result | Early refusal and Cancel report their actual HRESULT. An attempted permanent deletion supplies its own receipt. Verify valid, missing, malformed and contradictory receipts. Partial and indeterminate outcomes retain their retry restrictions. Cover both executors. |
| 2. Ordinary Del and Recycle refusal | On the live SMB fixture, observe the provider signal, admitted Delete mode and the two-button question. Exercise a separate late verified refusal with multiple endpoints, parallel workers and Cancel. Assert which grant was consumed and preserve the original's non-commit receipt. An oversized item and unknown availability use the per-item route. |
| 3. SMB Permanent Delete | Run `Shift+Del` on the owned identity-less NAS fixture. Test metadata-only drift, same-kind path reuse and a new descendant against the chosen D-5 scope. Reject a selected file replaced by a folder, a real folder replaced by a junction and an observed child whose kind changes before mutation. Verify surviving objects, no-follow traversal, interlocks and archive exclusions. |
| 4. Distinctness and provider routes | Offer on verified disjoint native volumes. Keep the same-volume hard-link and BUG-09 cross-view refusals, including post-replacement source retention. Qualify eligible same-share SMB with comparable identities or the controlled sharing probe. Exercise the unenforced probe and record supported and withheld Local/SMB and non-Local profile pairs. |
| 5. Changed collision and Native handoff | Test selected-root and merge child collisions, a destination appearing after preflight, and source or destination replacement while consent waits. With a conditional or checkbox grant active, a changed identity cannot cause removal until a fresh visible consent. A destination that is missing or no longer eligible keeps the source. |
| 6. Native merge result | All-discard with confirmed empty-root removal is `NotPublished` and `Removed`. Discard plus Skip with zero renames is `NotPublished` with a retained root and committed partial work. A confirmed child rename plus a discard retains `Published`. A confirmed rename plus an indeterminate source-only removal retains the publication proof and reports the indeterminate outcome. Keep existing destinations and prevent replay. |
| 7. Repeat scope and overlapping rules | With a checkbox grant active, exercise successive pairs where two enabled rules disagree, such as incoming newer and source smaller. If the approved scope leaves no opposing predicates, exercise disagreement with synthetic grants in the arbiter test. Test both same-size-and-date rule replacements and single credit on agreement. Verify the approved repeat scope with a later newer or larger source and a D-4 grant on the same endpoint. Cover read-only occupants, comparison boundaries and unknown facts. |
| 8. Presentation and decisions | Check zero, one and two extra actions in the popup and mirror, popup height, generation safety, keyboard/UIA order, long localized labels at relevant DPI, default/Escape Cancel, and Issues and Result counts grounded in their decision and terminal receipts. |

## 7. Verification and closeout

[Local profile evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-04_021000_i68_native_profiles/README.md) records the
focused x64 Debug and ASan Debug passes and the ARM64 Release build.

- Register each new case in the owning suite and any applicable family and native inventory.
  Verify each File Operations case is reachable through `kFileOpsFamilyDefinitions` and
  appears in the family's results. Use `test.ps1 -Explain` and affected test-enabled x64
  Debug, Release and ASan Debug coverage.
  Include File Operations and focused Commands keyboard/UIA, provider and source-contract
  checks. Run `Tools/Tests/TestHarnessSourceContracts.Tests.ps1` for relevant harness or
  inventory changes. Use ARM64 builds and any required runtime gates. At delivery, run
  `test.ps1 -Mode PrePush`.
- Use the existing marked sandboxes. Real two-volume coverage needs
  `-AllowAlternateVolumeTestRoot` on an authorized alternate root. Run the updated
  `Delete_NasFileIdInfoUnsupportedByName` and the ordinary Del witness under the approved
  `REDSALAMANDER_SELFTEST_SMB_ROOT`. Preserve guarded Recycle coverage from
  `FileOps_SmbRecycleRefusal`. A missing or unsuitable prerequisite leaves the relevant
  live qualification pending.
- Pair Release before/after SMB delete measurements on comparable owned trees. Record time
  to visible consent and from answer to terminal result, enumerations and entries hashed
  or walked, HRESULT and verified surviving objects. Reuse the `FileOps.Local.ByNameWalk.*`
  evidence where applicable. For noncolliding Native Move, use the same fixture before and
  after and compare identity-probe counts for zero added work. Record the collision-heavy
  Native workload with an active policy separately. Retain evidence under
  `Measurements/TestRuns/` and archive under `Specs/TestRuns/`.
- Run `Tools/Get-SpecInventory.ps1 -FailOnFindings -NoReports` and
  `Tools/Test-Changelog.ps1`. Run the spec information architecture and localization
  contract Pester checks when their affected validation applies. Follow the owning
  desktop-lease and test-harness contracts for interactive evidence.
- Resolve and record both owner decisions and their costs before enabling either broader
  deletion rule. Close R-D1, RB5 and RB6 only with their qualified coverage and documented
  limits. Reconcile [NormativeConsistency.json](../../NormativeConsistency.json) with
  implementation and evidence. Move I68 to `Specs/Plans/Done/` only after the remaining
  accepted gates pass, with the Done index and protected-history admission.

## 8. Delivery and validation

| Slice | GitHub main merge | Delivered behavior |
| --- | --- | --- |
| D-6 | `4191dee20a` [PR #492](https://github.com/RedSalamanders/RedSalamander/pull/492) | Pair the terminal Recycle escalation HRESULT and receipt in both executors. |
| D-4 | `314e2838f5` [PR #494](https://github.com/RedSalamanders/RedSalamander/pull/494) | Use explicit SMB Recycle signals and scope the permanent-delete grant to the proved source endpoint. |
| D-1 | `3bb09211ff` [PR #496](https://github.com/RedSalamanders/RedSalamander/pull/496) | Qualify distinct opened native volumes and controlled same-share SMB, with refusals for unproved aliases and views. |
| D-2 | `c0524a95f5` [PR #497](https://github.com/RedSalamanders/RedSalamander/pull/497) | Resolve overlapping decisions before checkbox fallback and credit each accepted pair once. |
| D-5 | `88d7e33cf2` [PR #498](https://github.com/RedSalamanders/RedSalamander/pull/498) | Preserve expected facts and selected membership. Reuse the regular-file observation on the deleting handle. |
| D-3 | `4fafd8a31a` [PR #499](https://github.com/RedSalamanders/RedSalamander/pull/499) | Verify source-only removal for eligible Native Move roots and merge children. Scope repeated deletion to same-size-and-date pairs. |

The focused x64 Debug, Release and ASan Debug checks and the ARM64 Release
cross-build are recorded in [local native profiles](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-04_021000_i68_native_profiles/README.md).
The [delivery validation archive](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-04_023900_i68_delivery_validation/README.md)
records the corrected PrePush change verdict, hosted x64 File Operations and
Commands results, and the original tooling failure. The ASan dependency fix
was merged as [PR #500](https://github.com/RedSalamanders/RedSalamander/pull/500).
Hosted ARM64 runtime and production Release qualification continue under the
[hosted CI contract](../../Build/Build_UnifiedCI.md).

I68 closes R-D1, RB5 and RB6 for the qualified Local paths. D-3 preserves
same-size-and-date repeat. D-5 preserves the selected membership and expected
facts, including the deleting-handle type veto. Cross-export and non-Local
pairs require independent proof before source removal. D-4 qualifies the
explicit-signal and guarded paths exercised on the registered share. Live
redirected Recycle and genuinely oversized Shell witnesses remain unqualified,
and translated strings retain their documented review status.
