# I71 File Operations residuals and qualification

**ACTIVE · P0 · 25 December 2026** · [Work index](README.md) · [I69 delivery record](../Done/FileOperations_DecisionsAndResults_2026-12-14.md)

**Owner** · File Operations maintainer. I71 owns the unfinished I69 work, including the inherited I18 and I64 scope and the I68 environment checks handed to I69. Preserve [OD-1–OD-5](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#everyday-behavior). Keep Tier 1 Local, SMB, archive and common UI work ahead of Tier 2 provider sign-off. Independent provider regressions can proceed.

**Planned at** · `0ffd5178446b1a30dc86b01cd4349d8b979995db`. Before resuming, inspect `git diff --stat 0ffd51784..HEAD -- Common Plugins RedSalamander Tests Tools Specs/FileSystem Specs/UI docs` and `git status --short`.

**Authoritative specs** · [File Operations](../../FileSystem/FileSystem_FileOperations.md), [popup](../../UI/UI_FileOperationsPopup.md), [bridge](../../Core/Core_FileSystemBridge.md), [provider contract](../../Plugins/Plugins_VirtualFileSystem.md), [settings](../../Core/Core_Settings.md) and [run evidence](../../Testing/Testing_RunEvidence.md). The route-specific provider specs appear below.

## Evidence at handoff

The [I69 desktop evidence](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#desktop-evidence) records the focused passes, the failed 21 December x64 Release Full and the partial PrePush coverage. Match any evidence reused here to the tested revision, build and route.

- The [22 December run](../../../Measurements/TestRuns/83362b62bc84/FileOps/2026-12-22_123000_i69_tier1_and_provider_checks/README.md) passed the scoped discovery, collision, Recycle, archive and registered provider checks. Bridge Copy and Managed Move restored eight of eight weak-identity SMB folder dates. Equal-shape timing and live weak-identity disconnect remain open.
- [Explorer Rename and clipboard](../../../Measurements/TestRuns/46dd84d81e9b/FileOps/2026-12-23_084027_i69_release_desktop_checks/README.md) passed the focused x64 Release replay. Explorer Create Folder was checked on disk. Wider paired Explorer measurements remain open.
- [Cut retained items again](../../../Measurements/TestRuns/39776167f086/FileOps/2026-12-23_180435_i69_retained_cut_uia/README.md) passed on production x64 Release with both input methods. The fixes and evidence are merged through [PR #565](https://github.com/RedSalamanders/RedSalamander/pull/565).

## 25 December checkpoint

The [scoped x64 Release evidence](../../../Measurements/TestRuns/0fb6a91145f6/FileOps/2026-12-25_170112_i71_x64_release/README.md) verifies two Local access fixes. Ordinary permanent Delete succeeds when the ACL grants Delete and denies attribute writes. Cross-volume Move reports a retained read-only original on denied cleanup and continues. The known-noncommit Retry retains its verified destination and uses one writer. The plug-in host guide now describes typed route admission and Copy-only Move.

The collection, Local route comparison, permanent Delete, Recycle, archive, discovery and controlled provider checks passed. The SMB transfer shapes passed their byte and concurrency assertions, followed by a failed parallel Move Retry and an unverified nested Move. Exact SMB Rename and the loopback Bridge Copy witness lacked their required fixture capabilities. The desktop attempts did not complete the paired Explorer Delete comparison. Live providers still need their declared profiles or device. Full qualification remains open.

### SMB Delete admission and matching Move collisions

The [focused x64 Release record](../../../Measurements/TestRuns/351db3b6ea8f/FileOps/2026-12-25_190600_i71_smb_delete_collision_repeat/README.md)
covers a mixed Delete during a running SMB Copy and **Apply to all** for **Delete this source file**.
The [File Operations contract](../../FileSystem/FileSystem_FileOperations.md#overlapping-operation-interlock)
defines which paths can proceed and preserves revalidation for each removal.

### SMB Recycle fallback

Two permanent Delete fallbacks reported an identity change after Recycle returned `ERROR_NOT_SUPPORTED`.
Metadata-only probes on the affected share observed alternating creation times with the same file index,
size, attributes and last-write time. The provider now samples regular files on qualified SMB shares
using the same requested access as the final Delete. Four [focused x64 Release checks](../../../Measurements/TestRuns/be9b956c5c0d/FileOps/2026-12-25_230313_i71_smb_delete_metadata/README.md)
passed, including consent and removal on the SMB fixture and refusal when a selected item changed.

## 26 December checkpoint

The paired Explorer Delete comparison completed all eight trials on NTFS in both run orders. Ordinary files were removed after one confirmation on each surface. Explorer offered elevation for the read-only file. RedSalamander asked for separate read-only consent and then reported `Outcome unknown` with `0x800703E4`. The read-only originals retained their ID, bytes, timestamp and attributes. This was the baseline result-classification discrepancy. [Paired Delete and SMB Move evidence](../../../Measurements/TestRuns/bb43afb3e292/FileOps/2026-12-26_123324_i71_explorer_smb_move/README.md)

Parallel SMB Move Retry reproduced on the direct weak-identity share and passed after the publication was kept protected by its original handle. The run matched the held file to the final name before and after consent. One Retry removed the original with four file writers in total. The nested Move passed for 13 files and six directories, including the zero-byte file and both empty directories. The scoped Local ACL, queue interlock, SMB Delete and SMB Recycle cases passed on the same x64 Release receipt. Keep the wider Tier 1 comparisons and live SMB disconnect open before Tier 2 sign-off. [Focused x64 Release results](../../../Measurements/TestRuns/bb43afb3e292/FileOps/2026-12-26_123324_i71_explorer_smb_move/README.md#verified-x64-release-fix)

After merge, `5b06f5607` passed `FileOps_SelectionShapeSmb` on a fresh test-enabled x64 Release build. One removal-only Retry finished the four-file Move with four writers in total. Nested Move delivered 13 files and six directories with matching directory last-write times, removed the source tree, and left no staging artifacts. The focused run had zero skips, failures or sandbox audit issues. [Merged-main x64 Release replay](../../../Measurements/TestRuns/5b06f5607e08/FileOps/2026-12-26_145451_i71_merged_smb_move/README.md)

The exact local read-only Delete task reproduced `0x800703E4` after both consents. On the corrected x64 Release build, the task reported **Access denied** with zero indeterminate items and preserved the original. The authorized control removed the read-only file after the same two consents. The focused case passed with zero sandbox audit issues. [Read-only Delete ACL replay](../../../Measurements/TestRuns/bcd8b0f8da4a/FileOps/2026-12-26_160542_i71_readonly_delete_acl/README.md)

## 27 December checkpoint

The four File Operations failures and related Commands confirmation failure in the [hosted Release run](https://github.com/RedSalamanders/RedSalamander/actions/runs/51977848037) reproduced on unchanged x64 Release and passed on the corrected test-enabled build. A protected SMB stage now applies metadata through its retained writable handle. By-name SMB Delete refuses a path held by Recycle before asking for consent. Waiting behind an active transfer and processing unrelated selected items still pass their controls.

The Issues test checks the specific localized Recycle diagnostic. The pane mirror and task card reask when the comparison changes, and the Commands confirmation uses the qualified common parent. Seven additional Tier 1 controls passed, including collected conflicts, registered SMB Delete, parallel and nested SMB Move, the read-only Delete ACL replay, and Change Attributes. All 12 focused cases completed with no failures, skips or sandbox audit issues. [Local x64 Release evidence](../../../Measurements/TestRuns/5d9306c87605/FileOps/2026-12-27_180912_i71_hosted_fileops/README.md)

### Paired Explorer and SMB measurements

All 36 paired NTFS trials passed on x64 Release in both run orders. The wider desktop set covered Copy, Move, Rename, Create Folder, Replace, Merge, Recycle and permanent Delete. RedSalamander reported **Access denied** after read-only Delete consent in both orders and preserved the original. Ordinary Delete succeeded with the same rights that denied attribute writes. The evidence records prompts, bytes, identity, dates, and operation-to-disk timings. [Paired desktop results](../../../Measurements/TestRuns/46e481a11d29/FileOps/2026-12-27_194644_i71_tier1_explorer_smb_pairs/README.md#explorer-comparison)

The matched nine-file SMB folder copies recorded 81 client create/open requests per sample on Native and Bridge. Selected leaves used Bridge through automatic admission and by explicit request, with 117 requests per sample. All eight timed samples preserved source and destination bytes. Native collection at this revision required fixed-drive parents. The regular selection-shape check also passed parallel Move Retry and the 13-file nested Move. [SMB route and open counts](../../../Measurements/TestRuns/46e481a11d29/FileOps/2026-12-27_194644_i71_tier1_explorer_smb_pairs/README.md#equal-shape-copy-on-the-registered-smb-share)

The registered share confirmed weak identity. Actual UNC renames with controlled lost replies passed at the ordinary rename and both case-only hops. Each left exactly one surviving payload and an unknown receipt. A live post-rename transport disconnect remains open because the registered fixture shares the NAS transport. The mounted filesystem fixtures were unavailable during this comparison. Finish Tier 1 before starting Tier 2. PrePush, Full, native ARM64 and a hosted rerun remain open. [Rename and disconnect evidence](../../../Measurements/TestRuns/46e481a11d29/FileOps/2026-12-27_194644_i71_tier1_explorer_smb_pairs/README.md#weak-identity-smb-rename-and-disconnect)

## 28 December checkpoint

The merged x64 Release build passed the A–C folder Move cases, the collection and injected disk-full controls, metadata consent, clipboard Paste, pane focus, confirmation settings, and the Local archive checks. It also passed the admission baseline at 1, 128 and 4,096 roots across Local, alternate-volume and loopback routes. The separate harness build passed Change Case without taking focus, clipboard readiness and Cancel, archive export through loopback SMB, and the 1,024-root whole-command admission check. The desktop handoff timed out before the New Folder, Find, Compare and Viewer case bodies ran.

At 1,000 and 10,000 files, Native Local collection delivered 900 and 9,900 independent files before showing one question about 100 collisions. Both inventories and byte checks passed. In a separate 500-item batch, one same-size-and-date grant handled 497 pairs and each differing pair asked again. The exact policy-selection and ready-question p95 checks remain open.

An unelevated copy to a disposable FAT32 volume rejected the 4 GiB file, preserved its original, and delivered the independent sibling. The exFAT task showed both files copied, with the exact large-file length. Its observer timed out before verifying the checksum. The mounted NTFS Move returned the documented linked-ancestor refusal. The checksum replay and mounted NTFS admission still need the owned disks. [Source-bound x64 Release evidence](../../../Measurements/TestRuns/dfad78153d8b/FileOps/2026-12-27_223204_i71_tier1_followup/README.md)

## 28 December desktop and volume replay

The merged test-enabled x64 Release build at `091bbe548` passed New Folder Enter/Escape, Find action buttons, Compare navigation and Viewer same-instance reopen. All four reached their case bodies under the desktop lease and had clean sandbox audits.

exFAT Copy delivered the 4 GiB file and the independent sibling. The source and destination SHA-256 matched, and the destination contained exactly those two files. The mounted NTFS trace recorded 144 verified samples at 1, 128 and 4,096 roots before the local driver deadline interrupted the later loopback controls. The focused 1,024-root native admission replay passed with 48 additional mounted samples across all six routes and zero owned foreground transitions. The disposable disks detached cleanly. [Focused x64 Release evidence](../../../Measurements/TestRuns/091bbe548a09/FileOps/2026-12-28_100022_i71_desktop_and_owned_volumes/README.md)

## 28 December remaining Tier 1 replay

Keep both Reveal focused the exact `report (3).txt` and Compare Directories selected it among the three right-side differences. Both volume shapes passed. The Local safety replay also verified affected-pane refresh, intact selection, same-object and hard-link refusals, case-only Rename rollback, and real ACL denial before and after folder publication.

The oversized sparse Recycle probe exposed a permanent-removal status with no bin entry. The Local provider now refuses sparse or compressed files larger than their source volume before handing them to the Shell. The final Release replay checked the size refusal, one permanent-delete question, Skip, exact retention, and Recycle of the independent sibling. The SMB refusal and bulk resume controls passed.

The registered NAS and Windows loopback covered exact Rename refusal and success according to their identity capabilities, Recycle fallback, nested metadata, and the Bridge replacement race. The raw NAS reader observed 1,000 successful replacing renames with no missing names or partial bytes. Continuous Windows loopback stopped at 21 replacements and retained the final payload. Loopback with a paced reader completed all 1,000. The checked routes and earlier attempts remain in the evidence.

Isolated policy selection over 1,024 pre-classified roots passed its 1 ms p95 target. Ready-question display timing remained open after this replay. The provider tier is pending Tier 1. [Focused x64 Release evidence](../../../Measurements/TestRuns/6d7888dfad56/FileOps/2026-12-28_115126_i71_remaining_tier1/README.md)

## 28 December ready questions and Native SMB Copy

The x64 Release probe binds each worker-ready question to the matching displayed popup frame. The final build prepares a complete first frame before showing a new popup. The warm popup met 50 ms with conservative p95 bounds of 48.6 and 49.7 ms. Cold p95 improved from 80.2 ms to 58.0 and 62.0 ms across the two final runs. The cold target stays open. The raw rows retain the unobserved warm sample from each final run.

Native folder Copy collected ordinary direct-child conflicts on the qualified SMB 3.1 loopback share. With ten collisions, all 118 independent files finished before the question. The matched inline route asked before they completed. The traced samples recorded 2,008 client opens inline and 2,716 with collection. Both collision-free routes recorded 2,118. Replace, changed-incumbent and Cancel checks preserved exact bytes and timestamps with the expected stage accounting.

The exact Tier 1 replays also covered Local metadata consent, interlock ordering, UNC archive exports, reparse Copy, successive mirror questions, the Local folder pairs and the registered weak-identity NAS routes. The final receipt included a metadata replay that preserved both the Mark of the Web and an independent named stream on the NAS. The separate Local scale run already recorded 1,000 and 10,000 files with 100 conflicts. Keep the remaining fixtures and wider coverage open. [Ready questions and SMB evidence](../../../Measurements/TestRuns/03f0e0b1102f/FileOps/2026-12-28_142837_i71_ready_questions_and_native_smb/README.md), [Local scale evidence](../../../Measurements/TestRuns/dfad78153d8b/FileOps/2026-12-27_223204_i71_tier1_followup/README.md#focused-harness-follow-up)

## 28 December merged-main popup and SMB Copy

The test-enabled x64 Release replay of merged `682948fbe` met the 50 ms warm popup target twice, at 34.4 and 32.1 ms p95. The other warm run was inconclusive after two late frame confirmations and one unobserved sample. Cold p95 to a confirmed refresh was 54.1, 65.0 and 51.4 ms. The first-display bounds proved two misses and left one run inconclusive. The cold target stays open.

The collected Native SMB route published all 118 independent files before asking about the ten collisions in both route orders. Both inline controls asked with zero independent files ready. The run verified matching Skip, Replace, a changed incumbent and Cancel, including byte readback and stage cleanup. The replay recorded elapsed timings on the owned SMB 3.1 loopback fixture. The earlier traced run supplies the client open counts. [Merged-main x64 Release evidence](../../../Measurements/TestRuns/682948fbe9d5/FileOps/2026-12-28_163040_i71_merged_popup_smb/README.md)

## 28 December cold popup and cross-export Move

The test-enabled x64 Release fix on `0e650ae49` prepares the first frame for a single show, presents the opaque client directly to the HWND, and defers the initial scrollbar work until needed. Over 240 decisions per mode, the pooled first-display p95 upper bound was 47.584 ms cold and 42.781 ms warm. Four of five cold runs and all five warm runs met 50 ms individually. The other cold run bounded first-display p95 between 39.332 and 51.588 ms. All 480 questions accepted Skip and preserved both payloads. [Timing runs and exact receipts](../../../Measurements/TestRuns/0e650ae497ec/FileOps/2026-12-28_171038_i71_cold_popup_tier1/README.md#timing-results)

The independent loopback Move between D$ and C$ verified distinct backing volumes, exact destination bytes, source removal and a clean inventory. The same-object control used the localhost and 127.0.0.1 aliases of the D$ file. RedSalamander refused the Move with the same-item reason, preserved the file ID and bytes, and left no staging files. Both sandbox audits passed after the two older C: reports were archived with their hashes verified. Ten additional focused cases passed, covering popup cadence and recovery, decision routing, collected SMB Copy, ACL cleanup, queue interlock, matching decisions, UNC archive export, SMB metadata and mixed SMB Move. [Focused Tier 1 evidence](../../../Measurements/TestRuns/0e650ae497ec/FileOps/2026-12-28_171038_i71_cold_popup_tier1/README.md#tier-1-replays)

## 28 December merged-main cold popup and cross-export Move

The test-enabled x64 Release replay of merged `3a1f22869` completed five processes and 240 questions per mode. Cold first-display p95 was bounded at 40.595–50.611 ms. Two runs met 50 ms and three were inconclusive at this checkpoint. All five warm runs met the target, with a pooled p95 upper bound of 41.485 ms. All questions accepted Skip and preserved both payloads. [Merged-main timing evidence](../../../Measurements/TestRuns/3a1f22869731/FileOps/2026-12-28_194156_i71_merged_main_cold_popup_cross_export/README.md#cold-and-warm-popup-timing)

On the same Release receipt, the Windows loopback D$ to C$ Move reached the distinct destination volume with exact bytes, removed its source and left a clean inventory. The same-object alias Move showed the same-item refusal and preserved the original ID, bytes and single-entry inventory. Both sandbox audits passed. [Merged-main cross-export evidence](../../../Measurements/TestRuns/3a1f22869731/FileOps/2026-12-28_194156_i71_merged_main_cold_popup_cross_export/README.md#cross-export-move-and-same-object-alias-refusal)

## 28 December cold timing confirmation and focused Tier 1 replay

The sharper first-frame observer established a cold miss with JSONL capture before the fix. The final test-enabled x64 Release build skips hidden native scrollbar updates and measures ordinary timing with its dedicated frame trace. Across all ten ordinary processes, cold p95 was bounded at 44.989–48.229 ms for 480 questions and met the 50 ms target. The five additional cold processes all met it individually. Warm p95 was bounded at 39.094–45.453 ms. The separate detailed capture cold result remains inconclusive. [Source-bound timing results](../../../Measurements/TestRuns/bd11dc4c559e/FileOps/2026-12-28_204152_i71_cold_popup_timing_confirmation/README.md#cold-popup-timing)

Sixteen selected Tier 1 cases passed, including scrollbar and decision controls, case-sensitive Move matching, metadata consent and hydration, cross-volume ACL behavior, synthetic Drop, archive and reparse routes, and controlled plus collected SMB cases. The initial alternate-volume metadata skip and its passing rerun are retained. The Windows bin quota and redirected Recycle still need isolated fixtures. Keep the live SMB disconnect, wider Tier 1 coverage and human translation reviews open. [Tier 1 results](../../../Measurements/TestRuns/bd11dc4c559e/FileOps/2026-12-28_204152_i71_cold_popup_timing_confirmation/README.md#focused-tier-1-cases)

## 29 December Tier 1 input and routing

Merged x64 Release passed the three pane-input checks after one foreground handoff retry. The final focused build passed same-folder Paste, deeper Native SMB Copy, repeated Copy and Move ordering, and Local-to-SMB loopback Copy. The archive retains the initial Paste assertion failure, the corrected admission check, localization evidence and the Recycle fixture probe. [Source-bound results](../../../Measurements/TestRuns/8202d440c12d/FileOps/2026-12-29_123505_i71_tier1_input_routes/README.md)

## 29 December Recycle quota and redirected SMB

On a disposable NTFS disk, Windows offered Recycle for a 4 MiB file and then removed it permanently under a 1 MiB quota. A 32 KiB file recycled at that quota, and 4 MiB recycled at 16 MiB. The Local provider now refuses an ordinary local file above an explicit fixed-volume quota before calling the Shell. The corrected x64 Release provider returned the size refusal with a known non-commit and preserved the exact 4 MiB source in the process-local quota replay. Windows canceled the candidate disk elevation request before the live quota and pane replays began.

Windows Shell recycled the exact file from Documents redirected to a guest-only SMB share. An ordinary folder on the same share refused Recycle and retained its file. The guest restored Documents and the exact bin entries were purged. Application Control blocked the native guest probe, so the end-to-end x64 Release redirected UNC case remains open. Six focused Release cases passed across Batch Rename cancellation, directory cache, archive output guards, ordinary SMB Recycle refusal, alert accessibility and queue interlock. [Quota and redirected Recycle evidence](../../../Measurements/TestRuns/d3d47ab9a2db/FileOps/2026-12-29_144258_i71_recycle_quota/README.md)

## 29 December merged-main Recycle quota replay

On test-enabled x64 Release at `c78718935`, the Local provider refused the allocated 4 MiB file under the actual 1 MiB NTFS bin quota and preserved the original. The pane's single item-specific Skip kept that file and recycled the small sibling. The provider recycled 32 KiB under the 1 MiB quota and 4 MiB under the 16 MiB quota. Both sandbox audits were clean and the temporary disk was detached. [Merged-main quota and pane evidence](../../../Measurements/TestRuns/c78718935a05/FileOps/2026-12-29_180117_i71_real_recycle_quota/README.md)

## Open qualification

- [x] Confirm the 50 ms cold ready-to-visible p95 on test-enabled x64 Release. [Focused confirmation](#28-december-cold-timing-confirmation-and-focused-tier-1-replay)

- [ ] Account for PrePush and Full on x64 and ARM64, including Desktop Full and native Windows ARM64 execution. Retain the previous failed and incomplete attempts and their exact receipts. Full stays open and was excluded from the archival change.
- [x] Measure collected Native SMB on an eligible same-share folder merge. The paired Explorer timings and the separate registered SMB timings remain recorded above.
- [ ] Complete the four human translation reviews for `cs-CZ`, `fr-FR`, `ja-JP` and `sk-SK`.
- [x] Complete exFAT byte readback and admission on the owned mounted NTFS volume. The 1,024-root native case passed, and the separate three-size run preserved the mounted witnesses before its loopback timeout.
- [x] Complete the foreground-dependent New Folder Enter/Escape, Find, Compare and Viewer checks. All four passed on merged x64 Release.
- [x] Replay the 1 MiB and 16 MiB quotas on the corrected x64 Release build using an independently mounted NTFS bin. The 4 MiB refusal and pane Skip preserved the original at 1 MiB. The small sibling and both positive controls recycled. [Quota evidence](#29-december-merged-main-recycle-quota-replay)
- [ ] Run RedSalamander x64 Release on a working redirected SMB Recycle fixture. The guest Shell verified the separate ordinary and redirected behaviors and the exact redirected-bin entry. Use a fixture that permits the Release test build.
- [ ] Obtain the physical MTP and live OneDrive Personal fixtures for Tier 2.
- [x] Verify an independent SMB export Move and a same-object alias refusal on the Windows loopback C$ and D$ fixture. [Cross-export evidence](../../../Measurements/TestRuns/0e650ae497ec/FileOps/2026-12-28_171038_i71_cold_popup_tier1/README.md#cross-export-move)
- [ ] Replay a live disconnect on a weak-identity SMB share. Preserve the controlled UNC and mapped-drive pass evidence and record which identity capabilities the live share provides.

**Paused or deferred** · The real disk-full Copy remains paused. Live Google Drive and SharePoint remain deferred. [I0](FileSystem_GoogleDrivePluginPlan_2026-03-08.md) owns deferred Google Drive qualification and [H3](Operation_FileOperations_LaterFeatures_2026-09-05.md) owns deferred OneDrive Business and SharePoint qualification.

## Tier 1 — Local, SMB, archives and common UI

Carry these open checklist items forward with their original acceptance conditions. Use the archived [cases A–C](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#check-the-result-on-disk) and [D–G](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#four-batch-checks) when matching focused evidence to each remaining route. For deeper native conflicts and folder Moves, check the routes that still ask inline before extending collection.

On local disk, use `REDSALAMANDER_FILEOPS_COMPARE_LOCAL_FOLDER_ROUTES=1` for the paired route comparison and `REDSALAMANDER_FILEOPS_COLLECTED_10K=1` for case G. Repeat the [paired comparison](../../Testing/Testing_PerformanceValidation.md) on SMB. The [earlier reviews](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#earlier-reviews) retain the F01–F27 findings, A1–A10 access audit and inherited I63 checks.

### 1.0 Reproduce before changing the warning

- [x] Record A–C and the Explorer Delete discrepancy. The paired NTFS runs used fresh equivalent trees in both orders, with the same unelevated account, ACL and access probes. The open requesting `FILE_WRITE_ATTRIBUTES` was denied, and Explorer offered elevation on the read-only file. RedSalamander followed OD-3. [Paired access and Explorer record](../../../Measurements/TestRuns/46e481a11d29/FileOps/2026-12-27_194644_i71_tier1_explorer_smb_pairs/README.md#explorer-comparison)

### 1.1 Protect the originals

- [ ] **F05, F06, F07** · Check the [Local Copy loops](../../../Plugins/FileSystem/FileSystem.FileOps.cpp) before each retry. Switch from native Move to a merge walk only after proving the first attempt changed nothing. Preserve every child's result. Inject a disconnect after an SMB rename on UNC and mapped paths, including both case-only hops. A lost rename reply is a hypothesis to test.
- [ ] **A2, A3, A5, A6, A7, F25** · Request minimum rights per step. Test ordinary and read-only files with Delete allowed and attribute writes denied. Keep both needs no destructive access to the occupant. Release only disposable app-owned watches, previews and thumbnails, then restore watches. Never close another program's handles or discard unsaved edits.
- [x] Reject only the [oversized file](https://learn.microsoft.com/en-us/windows/win32/fileio/filesystem-functionality-comparison) on FAT32 (4 GiB or more). The owned FAT32 case reported the limit, retained the original and copied the independent sibling. The later exFAT run checked the full 4 GiB checksum. [FAT32 evidence](#28-december-checkpoint) · [exFAT evidence](#28-december-desktop-and-volume-replay)
- [ ] Compare known needs including staging with [available space](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-getdiskfreespaceexw). Label estimates and avoid a full scan. The real disk-full Copy remains paused.

### 1.2 Make results dependable

- [x] **F13, A8** · The clipboard and admission replays checked the one-time Cut gate, cancellation before readiness, and protection for a newer clipboard generation. Change Attributes verified worker cancellation, a quiet no-op and a named warning for failed read-only restoration.
- [x] **F16** · Reveal focused the winning `report (3).txt` and Compare Directories selected it among the three right-side differences. The exact publication, both original occupants and the prior foreground were verified on one and two volumes. [Focused x64 Release evidence](../../../Measurements/TestRuns/6d7888dfad56/FileOps/2026-12-28_115126_i71_remaining_tier1/README.md)

### 1.3 Let independent files finish

- [ ] **Wider collection** · Native Copy and the [bridge](../../Core/Core_FileSystemBridge.md) share the queue for eligible files. The same-share SMB samples cover direct-child Native conflicts with exact identity and directory-chain proof. The deeper Native SMB replacement asked inline and completed all 65 files after the answer. Keep unproved routes inline. Before extending collection, verify folder Moves, plugin calls, progress, links, metadata, cancellation and cleanup.
- [x] Verify collection on the covered Local and Bridge routes. Untouched items wait without open handles, independent work settles before the question, and the question carries the number left. The 512-record and 4 MiB controls explain the early question once. A matching **Apply to all** rechecks waiting items, and changed facts break the grant. One answer skipped 2,000 matching items. The 500-collision policy batch asked separately for three differing pairs.
- [x] Verify controlled destination halts and collected replacement Retry. The injected disk-full cases checked both files again after the partial stage was removed. They covered recovery, Cancel, a changed occupant or original, repeated failure, and an indeterminate stage cleanup. Folder metadata waits for children to settle, and a published Move needing removal retains its exact cleanup authority. The real disk-full Copy stays paused.

### 1.4 Keep the defaults useful

- [ ] **Metadata** · Track preserved, absent, inapplicable, changed, omitted, failed and unassessed separately. Preserve merge-folder metadata and report unexpected permission loss.
- [ ] Keep ordinary compatible Copy fast and silent. [Local Copy](../../../Plugins/FileSystem/FileSystem.FileOps.cpp) can expose a new file before metadata transfer. When loss needs consent, decide before creating the final name or use a discardable private copy. If neither works, stop before writing. Report unexpected loss found after publication and keep the copy. Never offer a retroactive Skip.
- [ ] For compatible Copy with known loss of Mark of the Web, named streams or extended attributes, offer **Copy anyway / Skip item / Cancel**. Limit **Apply to all** to the same task, destination, provider profile and proven loss classes. Test 50 files losing only the marker (one question if checked), then one losing another stream (ask again). Count the marker and its stream once. No bypass of strict preservation, EFS, verification or Move protections. Check sparse expansion and hydration first.

**Settings** · Keep the [schema](../../SettingsStore.schema.json), controls, behavior and tests together.

| Setting | Default and scope |
|---|---|
| `fileOperations.metadataPolicy` (proposed) | Default `compatible` allows ordinary timestamp or attribute differences. `requirePreservation` requires proof before publication. Allow a task override. |
| `confirmations.confirmOn` | Off for `copy`, `move`, `paste`, `dragDrop` and `delete`. Each command uses one switch. Still proposed, off for `nonEmptyDirectoryDelete` and `directoryMerge`. Follow-up `userMenuCommand` defaults on. |
| `confirmations.showMessage` (proposed) | On for `metadataCompatibility` in an existing question. Follow-up defaults on for `stopSearch` and `offerCreateMissingFolder`, off for `closeFindResults` and idle `closeApplication`. |

Leave `hiddenSystemFileDelete`, `hiddenSystemDirectoryDelete`, `hiddenSystemFileOverwrite`, `readOnlyFileDelete` and `readOnlyFileOverwrite` out of `confirmOn` until each has a distinct approved effect and default.

### 1.5 Prove the whole workflow

- [ ] **A9, F27 checks** · The Local safety replay verified affected-pane refresh and retained selection. The isolated 1,024-root policy p95 passed its 1 ms target. The Local scale samples cover 1,000 and 10,000 items with 100 conflicts, and the collected Native SMB samples cover client opens. The [pre-merge cold popup replay](#28-december-cold-popup-and-cross-export-move) met its 50 ms target. The [focused x64 Release confirmation](#28-december-cold-timing-confirmation-and-focused-tier-1-replay) met the 50 ms cold target across 480 questions. The NTFS Move controls covered both case modes. Keep the remaining focus and case-sensitive paths open, including distinct `/Docs` and `/docs` where case matters.
- [x] **F22, F23** · Document typed Export and Import admission and the Copy-and-keep-originals choice in the plugin, cloud and S3 guides. Describe the fixed-drive and qualified same-share UNC routes for collected Native Copy. The checked guides contain no SMB offload or block-clone claim.
- [x] Run paired Explorer comparisons for Copy, Move, Rename, Create Folder, Replace, Merge, Recycle and permanent Delete.
- [ ] Cover both directions among disk, SMB, local sync folders and mounted archives. Reject unsupported directions before work. Mounted 7-Zip is export-only. Pack and Unpack have separate dialogs. Include aliases, links, hard links, hidden children, long paths, Unicode, sparse files, stale destinations, changed permissions, different volumes, disconnected shares and write-protected media.
- [x] Check same-folder Paste and ordering of repeated non-clipboard tasks. Copy created the renamed sibling. Move was refused before admission and kept the Cut payload. Repeated Local Copy and cross-volume Move waited for the first task and reported their own results.
- [ ] Finish the wider pane and command controls for Paste, Drop, Find, Compare, Viewer, extensions, F2, batch rename, Change Case, F7 and Ctrl+F8. Preserve mandatory task ordering even in Parallel. Check Verify, link policy, bandwidth, buffers, queue order and diagnostic limits against [settings](../../Core/Core_Settings.md).

**Other prompts** · User Menu, Find, idle Exit and missing-folder prompts do not block Tier 1. Ask before changing state. Cancel launches nothing. Offer creation only for a missing final component under a writable parent.

## Tier 2 — check each provider separately

These are risks found in source review. Reproduce each with controlled failures before claiming provider support. Withhold destructive recovery while the effect of an earlier request is unknown. Local success cannot clear a provider risk.

| Provider | Required evidence |
|---|---|
| [S3](../../FileSystem/FileSystem_S3.md) · F01, F14, F15 | Verify that the [journal](../../../Plugins/FileSystemS3/FileSystemS3.Directory.cpp) records a pending removal before DELETE. Lose the reply after success and preserve the destination. Check versioned, suspended (null version) and unversioned keys, paging, markers, skipped keys, partial deletion and new arrivals. Verify the restored object before releasing its backup. Keep Delete and Move. Recheck each current object immediately before removal, disclose the same-ETag race and preserve recovery records, delivered objects and backups on uncertainty. |
| [Google Drive](../../FileSystem/FileSystem_GoogleDrive.md) · F02, F04, F17, F21 | Add a child after the last listing in a [folder merge](../../../Plugins/FileSystemGoogleDrive/FileSystemGoogleDrive.cpp). Keep the folder unless the service enforces emptiness and identity at removal. Test shared roots, cancellation and routing with Verify on and off. |
| [OneDrive and SharePoint](../../FileSystem/FileSystem_MicrosoftDrive.md) · F03, F04, F15 | Keep the [last upload fragment](../../../Plugins/FileSystemMicrosoftDrive/FileSystemMicrosoftDrive.cpp) private until validation and Commit. Test empty, exact and short final fragments, extra input, cancellation and lost replies. Keep Replace off the bridge upload question until the final write can enforce the approved revision. Check Keep both and Skip against the original bytes. |
| [FTP, SFTP and SCP](../../FileSystem/FileSystem_FtpSftpScp.md) · F04, F17, F18 | Check each protocol. Propagate cancellation through upload and final rename. Recheck the occupant. Disclose approved backups once with their locations. Preserve unexpected backups for recovery. |
| [MTP](../../FileSystem/FileSystem_Mtp.md) · F08, F26 | Disconnect between removal and rename. Preserve the journal, temporary item and any new occupant. Align advertised and actual timeouts. Test reconnect and stale sessions. Keep destructive host commands disabled. |

For every provider, check the actual executor before offering Replace. A same-size, same-time substitute must fail identity and revision checks. Test both directions with Local and SMB, supported archive exports and relevant remote pairs. Keep [IMAP](../../FileSystem/FileSystem_Imap.md) and S3 Table read-only. Exercise missing and contradictory reports with Dummy. Record unsupported and untested routes separately.

## I68 handoff for another computer

Start with the [I68 delivery record](../Done/FileOperations_CollisionPoliciesAndPracticalDelete_2026-12-02.md#8-delivery-and-validation) and its [handoff summary in I69](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#i68-delivery-context).

Use the current source-removal contract when replaying D-3. **Delete this source file** authorizes one removal
by itself. With **Apply to all** checked and a qualified comparison, it repeats for later pairs with both
relations unchanged. The explicit
**Delete source files with matching names…** rule has its own confirmation because the two files may contain
different data. It requires the full name and each pair must still prove distinctness and the current revisions
before removal. **Delete all sources with this size and date comparison** repeats only while both relative
comparisons match the confirmed pair. A change to either relation opens a new question. Follow the [current
product invariants](../../FileSystem/FileSystem_FileOperations.md#product-invariants).

Refresh a clean checkout before starting and record the selected commit. Use the other computer's own
authorized, marked test sandbox and disposable files. Check each declared volume or share for the capabilities
the case needs. Acquire the interactive desktop lease with the operator's agreement before exercising Explorer,
foreground input or clipboard. Use the [test sandbox and lease contract](../../Testing/Testing_SelfTests.md) and
the [build and run evidence contract](../../Testing/Testing_RunEvidence.md).

```powershell
git fetch origin main
git switch main
git merge --ff-only origin/main
git rev-parse HEAD
.\test.ps1 -Explain
.\test.ps1 -Suite FileOps -CaseFilter FileOps_RepeatDecisionContracts -Platform x64 -Configuration Release
.\test.ps1 -Suite FileOps -CaseFilter FileOps_ReviewRemediationContracts -Platform x64 -Configuration Release
```

Run those focused cases for a Windows x64 baseline. On a native ARM64 machine, select `-Platform ARM64` and
retain the native receipts. Use `.\test.ps1 -Mode PrePush -Explain` and `.\test.ps1 -Full -Explain` to
inspect the required coverage. Record each executed case, source and build receipt, fixture capability,
prompts and terminal disk/card outcome. Carry skipped cases as open. For hosted coverage, inspect the
[native Release qualification run for the desktop baseline](https://github.com/RedSalamanders/RedSalamander/actions/runs/50744423811)
for actual jobs and results on that revision.

**Resume with the best available fixture.**

| Fixture | Next work and acceptance |
| --- | --- |
| Owned weak-identity SMB share | Use the completed folder-date replay as the reference for equivalent nested Native Copy, Bridge Copy and Managed Move. Run the separate live disconnect and equal-shape checks. Record source and target directory times, leaf bytes, retained originals, displayed metadata losses and an inventory of remaining stages. Record identity capabilities. For corroborated Delete or Recycle regressions, use `Delete_NasFileIdInfoUnsupportedByName` and `FileOps_SmbRecycleRefusal` on the applicable registered share. |
| Owned redirected Recycle, oversized Shell item, or independent SMB exports | Close the applicable I68 environment residual. Check the actual Shell status and Recycle contents before attributing the result to endpoint availability. Check source-scoped versus per-item consent and preservation on refusal. On cross-export Move, prove distinctness even when paths differ, with a same-object alias control. Keep the four satellite-language reviews open until a reader checks the prompts. |
| Disposable Local and registered SMB roots | Finish strict metadata preservation and consent for known stream, Mark of the Web and extended-attribute loss. Match source and selection shape across Native inline, Native collected and Bridge SMB timing. Record open counts and throughput with reversed order. Follow the [performance procedure](../../Testing/Testing_PerformanceValidation.md). |
| Native ARM64 | Verify native execution on the recorded source and finish the required PrePush and Full coverage. |
| FAT32, exFAT or live provider fixtures | Check FAT32's per-file limit and exFAT separately. Use a physical MTP device and disposable accounts for live SFTP and OneDrive Personal. Report each unavailable fixture explicitly. |

Keep the real disk-full Copy paused. Skip Google Drive and SharePoint in the follow-up. The
[I69 desktop evidence](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#desktop-evidence) records the completed SMB, Local and Curl replays. Use
[PR #554](https://github.com/RedSalamanders/RedSalamander/pull/554) for the merged Curl Rename fix and its
focused x64 evidence.

## Inherited I63 checks and related owners

The [I69 finding and review references](../Done/FileOperations_DecisionsAndResults_2026-12-14.md#earlier-reviews) retain the original audit context. Reconcile each remaining check with its exact evidence before changing status.

| Priority | I63 checks | What to verify |
|---|---|---|
| Tier 1 | RB1–RB4, RB7–RB9, RU7–RU8 | Correct size, dates and bytes in card, tooltip and UIA. Bound skip details, count actual replacements, check bulk eligibility and translations, separate permanent-delete actions and prevent blanket Skip on unavailable Recycle. |
| Tier 1 | RB10–RB14, RP2–RP3, RU2–RU4 | UNC aliases, sharing and open counts, link/type changes, 1,000 atomic replacements under a reader, 500 collisions, 2,000 policy items, guard exits, retained consent, read-only restoration, failed metadata inspection and plugin contract tests. |
| Tier 1 | RE2–RE3, RU5, RF7, RF9 | Concurrent queue admission, queue order in `FileOps_IdentityInterlockWaiting`, pause during preparation, readable wrapped results and no stale progress from a different file. Coordinate queue checks with I60. |
| Follow-up | RA1–RA3, RU1, RD1–RD2, RE1, RU6 | Right-click, Quick Search and Terminal focus, inactive selection, focus assertion and gallery. Temporary name recognition and cost, `FileOps.Queue.HeadHoldUs` and allocation costs. |
| Follow-up | RF1–RF6, RF8, RF10, RP1 | Layout baseline and shift, numeric widths, reveal and collapse, scroll anchor and gutter, idle cadence, deterministic gallery and layout documentation. Coordinate graph typography with I31. |
| Follow-up | RG1–RG3, RX1 | Resolve keep-awake during long preparation, test a real task and record Modern Standby evidence or a skip. Check the original I63 defaults against shipped behavior. |

RB5, RB6, R-D1 and RW1 remain closed. [I60](PreProduction_ReadinessAndSimplification_2026-11-07.md) owns queue fairness and shutdown coordination. [I62](ExplicitStateMachines_2026-11-10.md) owns state transitions. Preserve [I57](DeliveryReview_Remediation_2026-10-31.md) restart notices and the existing [I25](FileOperations_S3PathStyleCopyAndHarnessResiduals_2026-09-15.md), [I3](FileOperations_RemainingStressValidation_2026-08-04.md), [I29](FileOperations_PostMergeQualification_2026-10-05.md), [I34](Repository_QualificationFollowups_2026-10-22.md) and [I0](FileSystem_GoogleDrivePluginPlan_2026-03-08.md) scopes. Keep actual item paths, kind, action and available identity for [H3](Operation_FileOperations_LaterFeatures_2026-09-05.md). Persistent history and Undo remain on hold.

## STOP conditions

- Stop the affected operation if proceeding could destroy the only copy, reuse stale consent, or retry a change with an unknown outcome. Keep recoverable files and explain the next safe action.
- Withhold the affected route if the host, provider, ABI or owning contract disagree about what changed. Reconcile them and verify the result on disk before enabling it.
- If a fix needs a new DxUi pin, pause that part for the producer change and consumer validation. Continue independent work.

## Tests to start with

Use these focused tests during changes. The two-drive and SMB cases need registered, disposable roots. For A–G, check bytes, visible results and the number of questions and retries. Match each run to its build receipt.

```powershell
.\test.ps1 -Explain
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_ClearflowPhase01_DirectoryMerge -AllowAlternateVolumeTestRoot -Interactive
.\test.ps1 -Suite FileOps -CaseFilter Phase7_RecycleBinTestItemsPurged -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_R0fSmbContainment -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_Notes -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOps_QueuedAdmissionContracts -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOps_IdentityInterlockWaiting -Interactive
.\test.ps1 -Suite FileOps -CaseFilter Beeline_CopySkipLinksKeepsPlaceholders -AllowAlternateVolumeTestRoot -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_DecisionMirror -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOps_CollectedCollisions
.\test.ps1 -Suite FileOps -CaseFilter FileOps_CollectedCollisionDecisions -Interactive
.\test.ps1 -Suite FileOps -CaseFilter R0fGraph_FakeGraphReadWriteCreateRenameRecycle
.\test.ps1 -Platform x64 -Configuration Release -SkipBuild -Suites standalone.plugin-contract,standalone.settings-schema,standalone.filesystem-curl
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_SafetyRemediationContracts -AllowAlternateVolumeTestRoot -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOps_RepeatDecisionContracts -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_AdmissionBaseline -AllowAlternateVolumeTestRoot -Interactive
.\test.ps1 -Suite FileOps -CaseFilter Phase10_PermanentDelete -Interactive
.\test.ps1 -Suite Commands -CaseFilter cmd_pane_fileops_confirmation_provider_paths -Interactive
.\test.ps1 -Suite Commands -CaseFilter cmd_pane_fileops_routine_and_with_options_commands -Interactive
.\test.ps1 -Suite Commands -CaseFilter cmd_pane_clipboardPaste_uses_preferred_move_effect -Interactive
.\test.ps1 -Suite Commands -CaseFilter folderView_drop_integrity_guards
.\test.ps1 -Suite Commands -CaseFilter cmd_preferences_dialog_confirmation_apply_cancel -Interactive
```

For later steps run the decision mirror, repeated decisions, Recycle, archive, Commands, Compare and provider cases. Check keyboard, screen reader, narrow layouts, high contrast, bidirectional paths, 100–300% scaling and `cs-CZ`, `fr-FR`, `ja-JP` and `sk-SK`. Use the approved [test harness](../../Testing/Testing_SelfTests.md) and [performance procedure](../../Testing/Testing_PerformanceValidation.md).

Use the collected decision replay when the disk-full cases are paused. It covers capacity, Skip,
Cancel, Retry on locked files and the Local folder comparison. The full collection case exercises
destination halts including disk-full.

**Each change** updates its owning contracts, code, tests, resources and user guides together. Alongside the contracts linked above, check [commands](../../UI/UI_CommandMenuKeyboard.md), [Preferences](../../UI/UI_PreferencesDialog.md), [FolderView](../../UI/UI_FolderView.md), [FolderWindow](../../UI/UI_FolderWindow.md), [Find](../../UI/UI_FindFilesWindow.md), [Compare](../../Core/Core_CompareDirectories.md), [cache](../../Core/Core_DirectoryInfoCache.md), [localization](../../Core/Core_Localization.md), [plugin API](../../Plugins/Plugins_PluginAPI.md) and [VFS](../../Plugins/Plugins_VirtualFileSystem.md) where affected.

## Done criteria

- [ ] Record revision-bound evidence for both tiers, including PrePush and Full qualification on x64 and ARM64.
- [ ] Reconcile the owning contracts, `Specs/NormativeConsistency.json`, `capabilities.json` and `docs/` with the delivered behavior and its evidence.
- [ ] Finish deferred follow-ups or record their accepting owners before [closeout](../../README.md#plan-lifecycle). Keep unavailable or skipped scenarios open until their disposition is recorded.
